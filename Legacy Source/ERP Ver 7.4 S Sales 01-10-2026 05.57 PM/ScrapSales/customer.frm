VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{93E07915-5FBB-11D5-87AB-00C0A8562C82}#1.0#0"; "KSLDESC.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmCustomer 
   Caption         =   "Customer"
   ClientHeight    =   6345
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7080
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   FontTransparent =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6345
   ScaleWidth      =   7080
   WindowState     =   2  'Maximized
   Begin VB.Frame Buttonframe 
      Height          =   675
      Left            =   -15
      TabIndex        =   64
      Top             =   -135
      Width           =   11850
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":0000
         Height          =   510
         Index           =   14
         Left            =   5280
         Picture         =   "customer.frx":044A
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":0A93
         Height          =   510
         Index           =   6
         Left            =   2700
         Picture         =   "customer.frx":0EDD
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Next Record (Ctrl N)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":122A
         Height          =   510
         Index           =   0
         Left            =   45
         Picture         =   "customer.frx":1534
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Add (Ctrl +)"
         Top             =   135
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":18C7
         Height          =   510
         Index           =   5
         Left            =   2175
         Picture         =   "customer.frx":1D11
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "First Record (Ctrl F)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":2076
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
         Picture         =   "customer.frx":2380
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Delete (Ctrl -)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":271C
         Height          =   510
         Index           =   1
         Left            =   570
         Picture         =   "customer.frx":2A26
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Modify (Ctrl M)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   3
         Left            =   11220
         Picture         =   "customer.frx":2DA0
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "List (Ctrl L)"
         Top             =   135
         Visible         =   0   'False
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":3137
         Height          =   510
         Index           =   7
         Left            =   3225
         Picture         =   "customer.frx":3581
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Previous Record (Ctrl O)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":38D1
         Height          =   510
         Index           =   11
         Left            =   5760
         Picture         =   "customer.frx":3D1B
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Exit (Ctrl Q)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":40B0
         Height          =   510
         Index           =   9
         Left            =   4275
         Picture         =   "customer.frx":43BA
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Save (Ctrl S)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":475C
         Height          =   510
         Index           =   10
         Left            =   4800
         Picture         =   "customer.frx":4A66
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Cancel (Ctrl Z) "
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":4DE2
         Height          =   510
         Index           =   8
         Left            =   3750
         Picture         =   "customer.frx":522C
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Last Record (Ctrl E)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "customer.frx":558E
         Height          =   510
         Index           =   4
         Left            =   1665
         Picture         =   "customer.frx":5898
         Style           =   1  'Graphical
         TabIndex        =   5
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
         ForeColor       =   &H00C00000&
         Height          =   255
         Left            =   8880
         TabIndex        =   66
         Top             =   255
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
         ForeColor       =   &H00C00000&
         Height          =   255
         Left            =   7320
         TabIndex        =   65
         Top             =   255
         Width           =   1125
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   109
      Top             =   6045
      Width           =   7080
      _ExtentX        =   12488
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
            TextSave        =   "01/08/2026"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "07:52 PM"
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
      Height          =   7140
      Left            =   1515
      TabIndex        =   58
      Top             =   1320
      Width           =   11175
      _ExtentX        =   19711
      _ExtentY        =   12594
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Address"
      TabPicture(0)   =   "customer.frx":5C2D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame4"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Details"
      TabPicture(1)   =   "customer.frx":5C49
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame5"
      Tab(1).Control(1)=   "Frame7"
      Tab(1).ControlCount=   2
      Begin VB.Frame Frame7 
         Height          =   4770
         Left            =   -74850
         TabIndex        =   93
         Top             =   990
         Width           =   9645
         Begin VB.TextBox TXTFIELDS 
            DataField       =   "TINNO"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   36
            Left            =   1590
            MaxLength       =   30
            TabIndex        =   40
            Top             =   5865
            Width           =   2655
         End
         Begin VB.TextBox TXTFIELDS 
            DataField       =   "RANGE"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   33
            Left            =   1575
            MaxLength       =   50
            TabIndex        =   50
            Top             =   7260
            Width           =   7035
         End
         Begin VB.TextBox TXTFIELDS 
            DataField       =   "DIVISION"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   31
            Left            =   1590
            MaxLength       =   50
            TabIndex        =   49
            Top             =   6885
            Width           =   7035
         End
         Begin VB.TextBox TXTFIELDS 
            DataField       =   "COLLECTORATE"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   16
            Left            =   1590
            MaxLength       =   25
            TabIndex        =   48
            Top             =   6540
            Width           =   4395
         End
         Begin VB.TextBox dbname 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   3150
            Locked          =   -1  'True
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   225
            Width           =   5835
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "BRCODE"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   23
            Left            =   1800
            MaxLength       =   7
            TabIndex        =   34
            Top             =   240
            Width           =   1275
         End
         Begin VB.TextBox carrier 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000B&
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   2760
            Locked          =   -1  'True
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   1870
            Width           =   6240
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "CRLIMIT"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "##,##,##,#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            Enabled         =   0   'False
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   28
            Left            =   6075
            Locked          =   -1  'True
            MaxLength       =   13
            TabIndex        =   44
            Top             =   1095
            Width           =   2895
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "CARRIER_CODE"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   25
            Left            =   1800
            MaxLength       =   4
            TabIndex        =   47
            Top             =   1870
            Width           =   885
         End
         Begin VB.TextBox TXTFIELDS 
            DataField       =   "TNGST"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   14
            Left            =   1590
            MaxLength       =   30
            MultiLine       =   -1  'True
            TabIndex        =   36
            Top             =   5520
            Width           =   2655
         End
         Begin VB.TextBox TXTFIELDS 
            DataField       =   "CGST"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   15
            Left            =   1590
            MaxLength       =   30
            TabIndex        =   38
            Top             =   5175
            Width           =   2655
         End
         Begin VB.TextBox TXTFIELDS 
            DataField       =   "ECC"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   18
            Left            =   1590
            MaxLength       =   20
            TabIndex        =   42
            Top             =   6240
            Width           =   2655
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "PAY_TERMS"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   26
            Left            =   1800
            MaxLength       =   70
            MultiLine       =   -1  'True
            TabIndex        =   43
            Top             =   1080
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "CRDDAYS"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   27
            Left            =   1800
            MaxLength       =   3
            TabIndex        =   45
            Top             =   1485
            Width           =   885
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   24
            Left            =   3150
            Locked          =   -1  'True
            MaxLength       =   30
            MultiLine       =   -1  'True
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   620
            Width           =   5835
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "AGENT_CODE"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   29
            Left            =   1800
            MaxLength       =   7
            MultiLine       =   -1  'True
            TabIndex        =   35
            Top             =   620
            Width           =   1275
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "RC_NO"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   17
            Left            =   6075
            MaxLength       =   15
            TabIndex        =   46
            Top             =   1470
            Visible         =   0   'False
            Width           =   2895
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "CGSTDT"
            Height          =   225
            Index           =   1
            Left            =   6000
            TabIndex        =   39
            Top             =   5235
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   397
            _Version        =   393216
            BorderStyle     =   0
            MaxLength       =   10
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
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
            Left            =   5955
            TabIndex        =   52
            Top             =   5175
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            _Version        =   393216
            Format          =   146800641
            CurrentDate     =   37211
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "tngstdt"
            Height          =   225
            Index           =   0
            Left            =   6000
            TabIndex        =   37
            Top             =   5610
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   397
            _Version        =   393216
            BorderStyle     =   0
            MaxLength       =   10
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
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
            Left            =   5955
            TabIndex        =   51
            Top             =   5550
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            _Version        =   393216
            Format          =   146800641
            CurrentDate     =   37211
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "CGSTDT"
            Height          =   225
            Index           =   2
            Left            =   6000
            TabIndex        =   41
            Top             =   5940
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   397
            _Version        =   393216
            BorderStyle     =   0
            MaxLength       =   10
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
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
            DataField       =   "TINDT"
            Height          =   315
            Index           =   2
            Left            =   5955
            TabIndex        =   114
            Top             =   5880
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            _Version        =   393216
            Format          =   147324929
            CurrentDate     =   37211
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "TIN Date"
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
            Left            =   4800
            TabIndex        =   116
            Top             =   5940
            Width           =   660
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "TIN No."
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
            Left            =   360
            TabIndex        =   115
            Top             =   5940
            Width           =   570
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Range"
            DataField       =   "RANGE"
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
            Left            =   360
            TabIndex        =   108
            Top             =   7290
            Width           =   480
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Division"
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
            Left            =   360
            TabIndex        =   107
            Top             =   6960
            Width           =   555
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Collectorate"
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
            Index           =   11
            Left            =   360
            TabIndex        =   106
            Top             =   6600
            Width           =   840
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Rc.No."
            DataField       =   "RC_NO"
            Height          =   240
            Index           =   10
            Left            =   4920
            TabIndex        =   105
            Top             =   1515
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label DISTRIB 
            AutoSize        =   -1  'True
            Caption         =   "Agent 1"
            Height          =   240
            Index           =   0
            Left            =   285
            TabIndex        =   104
            Top             =   285
            Width           =   675
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Credit Limit"
            Height          =   240
            Index           =   15
            Left            =   4920
            TabIndex        =   103
            Top             =   1155
            Width           =   975
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Credit Days"
            Height          =   240
            Index           =   14
            Left            =   285
            TabIndex        =   102
            Top             =   1560
            Width           =   1050
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Payment Terms"
            Height          =   240
            Index           =   13
            Left            =   285
            TabIndex        =   101
            Top             =   1155
            Width           =   1425
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Carrier"
            Height          =   240
            Index           =   12
            Left            =   285
            TabIndex        =   100
            Top             =   1935
            Width           =   600
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "ECC No."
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
            Index           =   5
            Left            =   360
            TabIndex        =   99
            Top             =   6300
            Width           =   615
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "CST Date"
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
            Index           =   4
            Left            =   4800
            TabIndex        =   98
            Top             =   5205
            Width           =   705
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "TNGST Date"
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
            Index           =   3
            Left            =   4800
            TabIndex        =   97
            Top             =   5610
            Width           =   945
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "CST No."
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
            Index           =   2
            Left            =   360
            TabIndex        =   96
            Top             =   5235
            Width           =   615
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "TNGST No."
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
            Index           =   1
            Left            =   360
            TabIndex        =   95
            Top             =   5610
            Width           =   855
         End
         Begin VB.Label DISTRIB 
            AutoSize        =   -1  'True
            Caption         =   "Agent 2"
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
            Index           =   1
            Left            =   285
            TabIndex        =   94
            Top             =   690
            Width           =   555
         End
      End
      Begin VB.Frame Frame5 
         Height          =   660
         Left            =   -74850
         TabIndex        =   85
         Top             =   330
         Width           =   9645
         Begin VB.TextBox vendor 
            Appearance      =   0  'Flat
            DataField       =   "SLCODE"
            Enabled         =   0   'False
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   1800
            MaxLength       =   7
            TabIndex        =   87
            Top             =   225
            Width           =   1275
         End
         Begin VB.TextBox TXname 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            DataField       =   "SLNAME"
            Enabled         =   0   'False
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   3150
            Locked          =   -1  'True
            MaxLength       =   40
            TabIndex        =   86
            TabStop         =   0   'False
            Top             =   225
            Width           =   5865
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "*"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   1
            Left            =   1440
            TabIndex        =   137
            Top             =   240
            Width           =   60
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Id "
            ForeColor       =   &H00FF0000&
            Height          =   240
            Index           =   0
            Left            =   285
            TabIndex        =   88
            Top             =   315
            Width           =   1110
         End
      End
      Begin VB.Frame Frame4 
         Height          =   6690
         Left            =   120
         TabIndex        =   67
         Top             =   360
         Width           =   10755
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "email2"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   38
            Left            =   6240
            MaxLength       =   30
            TabIndex        =   127
            Top             =   5235
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "PAN"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   19
            Left            =   1875
            MaxLength       =   20
            TabIndex        =   123
            Top             =   3550
            Width           =   3015
         End
         Begin VB.ComboBox Combo1 
            DataField       =   "supptype"
            Height          =   360
            ItemData        =   "customer.frx":5C65
            Left            =   1890
            List            =   "customer.frx":5C6F
            TabIndex        =   122
            Text            =   "R-Registered"
            Top             =   680
            Width           =   1695
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "gststatecode"
            Enabled         =   0   'False
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   70
            Left            =   1875
            Locked          =   -1  'True
            MaxLength       =   5
            TabIndex        =   118
            Top             =   3960
            Width           =   3030
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "gstinno"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   69
            Left            =   6240
            Locked          =   -1  'True
            MaxLength       =   15
            TabIndex        =   22
            Top             =   3960
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "state_code"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   37
            Left            =   1875
            Locked          =   -1  'True
            MaxLength       =   5
            TabIndex        =   117
            Top             =   3165
            Width           =   705
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "contper"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   22
            Left            =   1875
            MaxLength       =   30
            TabIndex        =   29
            Top             =   5655
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "ADD3"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   34
            Left            =   1875
            MaxLength       =   50
            TabIndex        =   19
            Top             =   2325
            Width           =   7575
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "telegram"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   32
            Left            =   1875
            MaxLength       =   30
            TabIndex        =   25
            Top             =   4830
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "ABBR"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   1
            Left            =   1875
            MaxLength       =   5
            TabIndex        =   15
            Top             =   1095
            Width           =   1095
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "EMAIL"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   12
            Left            =   1875
            MaxLength       =   30
            TabIndex        =   27
            Top             =   5235
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "PHONE1"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   9
            Left            =   1875
            MaxLength       =   20
            TabIndex        =   23
            Top             =   4410
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "STATE"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   6
            Left            =   2625
            MaxLength       =   25
            TabIndex        =   32
            Top             =   3165
            Width           =   2280
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "areacode"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   5
            Left            =   1875
            MaxLength       =   4
            TabIndex        =   20
            Top             =   2745
            Width           =   705
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "SLCODE"
            Enabled         =   0   'False
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   0
            Left            =   1875
            MaxLength       =   7
            TabIndex        =   0
            Top             =   285
            Width           =   1095
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "ADD1"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   3
            Left            =   1875
            MaxLength       =   50
            TabIndex        =   17
            Top             =   1515
            Width           =   7575
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "ADD2"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   4
            Left            =   1875
            MaxLength       =   50
            TabIndex        =   18
            Top             =   1920
            Width           =   7575
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   35
            Left            =   5490
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   1095
            Width           =   3945
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000A&
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   30
            Left            =   2610
            Locked          =   -1  'True
            MaxLength       =   30
            MultiLine       =   -1  'True
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   2745
            Width           =   2290
         End
         Begin VB.TextBox prtyTXT 
            Appearance      =   0  'Flat
            DataField       =   "PARTY_TYPE"
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   4575
            MaxLength       =   2
            TabIndex        =   16
            Top             =   1095
            Width           =   870
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "COUNTRY"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   7
            Left            =   6240
            MaxLength       =   30
            TabIndex        =   33
            Top             =   3165
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "PIN"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   8
            Left            =   6240
            MaxLength       =   7
            TabIndex        =   21
            Top             =   2745
            Width           =   1020
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "PHONE2"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   10
            Left            =   6240
            MaxLength       =   20
            TabIndex        =   24
            Top             =   4410
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            DataField       =   "FAX"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   11
            Left            =   5730
            MaxLength       =   20
            TabIndex        =   26
            Top             =   6990
            Width           =   2940
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "WEBADDR"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   13
            Left            =   6240
            MaxLength       =   40
            TabIndex        =   28
            Top             =   4830
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "SLNAME"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   2
            Left            =   4245
            MaxLength       =   60
            TabIndex        =   14
            Top             =   285
            Width           =   5460
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "contphone"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   20
            Left            =   1875
            MaxLength       =   13
            TabIndex        =   31
            Top             =   6070
            Width           =   3015
         End
         Begin VB.TextBox TXTFIELDS 
            Appearance      =   0  'Flat
            DataField       =   "contdesg"
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   21
            Left            =   6240
            MaxLength       =   30
            TabIndex        =   30
            Top             =   5640
            Width           =   3015
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "*"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   12
            Left            =   5760
            TabIndex        =   136
            Top             =   3960
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "*"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   11
            Left            =   1560
            TabIndex        =   135
            Top             =   3960
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "*"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   10
            Left            =   1080
            TabIndex        =   134
            Top             =   3600
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "*"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   9
            Left            =   720
            TabIndex        =   133
            Top             =   2760
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "*"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   7
            Left            =   1680
            TabIndex        =   132
            Top             =   1920
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "*"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   6
            Left            =   1680
            TabIndex        =   131
            Top             =   1560
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "*"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   5
            Left            =   3960
            TabIndex        =   130
            Top             =   360
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "*"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   4
            Left            =   1440
            TabIndex        =   129
            Top             =   360
            Width           =   60
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "E-Mail 2 "
            Height          =   240
            Left            =   5055
            TabIndex        =   128
            Top             =   5280
            Width           =   765
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Address Line 3 "
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   315
            TabIndex        =   126
            Top             =   2400
            Width           =   1380
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Address Line 2 "
            ForeColor       =   &H00FF0000&
            Height          =   240
            Left            =   315
            TabIndex        =   125
            Top             =   1995
            Width           =   1380
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "PAN No. "
            ForeColor       =   &H00FF0000&
            Height          =   240
            Index           =   6
            Left            =   315
            TabIndex        =   124
            Top             =   3675
            Width           =   825
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Supplier Type"
            Height          =   240
            Index           =   2
            Left            =   315
            TabIndex        =   121
            Top             =   720
            Width           =   1275
         End
         Begin VB.Label Label99 
            AutoSize        =   -1  'True
            Caption         =   "GST State Id "
            ForeColor       =   &H00FF0000&
            Height          =   240
            Index           =   0
            Left            =   315
            TabIndex        =   120
            Top             =   4050
            Width           =   1485
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label1 
            Caption         =   "GSTIN "
            ForeColor       =   &H00C00000&
            Height          =   255
            Index           =   3
            Left            =   5050
            TabIndex        =   119
            Top             =   4005
            Width           =   855
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Type"
            Height          =   240
            Index           =   1
            Left            =   3060
            TabIndex        =   110
            Top             =   1155
            Width           =   1380
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Id "
            ForeColor       =   &H00FF0000&
            Height          =   240
            Index           =   0
            Left            =   315
            TabIndex        =   84
            Top             =   360
            Width           =   1110
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Name "
            ForeColor       =   &H00FF0000&
            Height          =   240
            Left            =   3345
            TabIndex        =   83
            Top             =   360
            Width           =   600
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Abbr"
            Height          =   240
            Left            =   315
            TabIndex        =   82
            Top             =   1155
            Width           =   435
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Address Line 1 "
            ForeColor       =   &H00FF0000&
            Height          =   240
            Left            =   315
            TabIndex        =   81
            Top             =   1575
            Width           =   1380
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "City  "
            ForeColor       =   &H00FF0000&
            Height          =   240
            Index           =   0
            Left            =   315
            TabIndex        =   80
            Top             =   2820
            Width           =   420
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "State"
            Height          =   240
            Left            =   315
            TabIndex        =   79
            Top             =   3240
            Width           =   465
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Country"
            Height          =   240
            Left            =   5055
            TabIndex        =   78
            Top             =   3225
            Width           =   675
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "PIN"
            Height          =   240
            Left            =   5055
            TabIndex        =   77
            Top             =   2820
            Width           =   330
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Phone 1"
            Height          =   240
            Left            =   315
            TabIndex        =   76
            Top             =   4485
            Width           =   735
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Fax"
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
            Left            =   4980
            TabIndex        =   75
            Top             =   7050
            Width           =   255
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "E-Mail 1 "
            Height          =   240
            Left            =   315
            TabIndex        =   74
            Top             =   5320
            Width           =   765
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Web site"
            Height          =   240
            Left            =   5055
            TabIndex        =   73
            Top             =   4880
            Width           =   795
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Telegram"
            Height          =   240
            Index           =   19
            Left            =   315
            TabIndex        =   72
            Top             =   4920
            Width           =   885
         End
         Begin VB.Label Label37 
            AutoSize        =   -1  'True
            Caption         =   "Phone 2"
            Height          =   240
            Left            =   5055
            TabIndex        =   71
            Top             =   4485
            Width           =   735
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Phone No."
            Height          =   240
            Index           =   9
            Left            =   315
            TabIndex        =   70
            Top             =   6100
            Width           =   945
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Contact Person"
            Height          =   240
            Index           =   7
            Left            =   315
            TabIndex        =   69
            Top             =   5685
            Width           =   1365
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Designation "
            Height          =   240
            Index           =   8
            Left            =   5055
            TabIndex        =   68
            Top             =   5685
            Width           =   1125
         End
      End
   End
   Begin VB.Frame Frame3 
      Height          =   5100
      Left            =   1560
      TabIndex        =   89
      Top             =   1680
      Visible         =   0   'False
      Width           =   8865
      Begin VB.CommandButton lovcancel 
         Caption         =   "&Cancel"
         DownPicture     =   "customer.frx":5C91
         Height          =   615
         Left            =   4740
         Picture         =   "customer.frx":6073
         Style           =   1  'Graphical
         TabIndex        =   91
         Top             =   4050
         Width           =   1185
      End
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "customer.frx":6446
         Height          =   615
         Left            =   3000
         Picture         =   "customer.frx":682C
         Style           =   1  'Graphical
         TabIndex        =   90
         Top             =   4050
         Width           =   1185
      End
      Begin KSLDESCOCX.Ksldesc Ksldesc1 
         Height          =   3300
         Left            =   960
         TabIndex        =   113
         Top             =   600
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   5821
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
         ForeColor       =   &H80000009&
         Height          =   315
         Left            =   45
         TabIndex        =   92
         Top             =   165
         Width           =   8775
      End
   End
   Begin VB.Frame Frame6 
      Height          =   2430
      Left            =   1560
      TabIndex        =   60
      Top             =   1560
      Visible         =   0   'False
      Width           =   7620
      Begin VB.CommandButton Command2 
         Caption         =   "&OK"
         DownPicture     =   "customer.frx":6BF2
         Height          =   615
         Left            =   2580
         Picture         =   "customer.frx":6FD8
         Style           =   1  'Graphical
         TabIndex        =   112
         Top             =   1680
         Width           =   975
      End
      Begin VB.CommandButton Command1 
         Cancel          =   -1  'True
         Caption         =   "&Cancel"
         DownPicture     =   "customer.frx":739E
         Height          =   615
         Left            =   4020
         Picture         =   "customer.frx":7780
         Style           =   1  'Graphical
         TabIndex        =   111
         Top             =   1680
         Width           =   975
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Height          =   360
         Left            =   2025
         TabIndex        =   63
         Top             =   870
         Width           =   5085
         _ExtentX        =   8969
         _ExtentY        =   635
         _Version        =   393216
         Text            =   "DataCombo1"
      End
      Begin VB.Label Label39 
         AutoSize        =   -1  'True
         Caption         =   "Supplier Name"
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
         Left            =   825
         TabIndex        =   62
         Top             =   960
         Width           =   1035
      End
      Begin VB.Label Label38 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "Find"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   315
         Left            =   45
         TabIndex        =   61
         Top             =   150
         Width           =   7530
      End
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Customer"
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
      TabIndex        =   59
      Top             =   900
      Width           =   1230
   End
End
Attribute VB_Name = "frmCustomer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim Rs As Recordset
Dim rs1 As Recordset
Dim DB As Connection
Dim Opt As String
Dim a As Integer
Dim sl As Integer
Dim prty As String
Dim found1, found2, found3 As Boolean
Dim cb, cb1, cg As Variant
Dim FLG As String
Dim dbs, crs, db1 As Variant
Dim ST1() As String
Dim p, l As Integer
Dim Str As String
Dim Myxl As Excel.Application
Private Sub BUTTON_Click(Index As Integer)
On Error Resume Next
Select Case Index
Case 14
        intervalMinutes = 0
        tmpfile = "S"
        tmppath1 = "d:\kalsofte\data\" & tmpfile & ".xls"
        
        Set Myxl = New Excel.Application
        
        Set XlBook = Myxl.Workbooks.Add
        Set XLSheet = XlBook.Worksheets(1)
        Myxl.Worksheets(1).Name = "Customer List"
        excelrecdate
        intervalMinutes = 0
Case 0
            Opt = "add"
            desc.Caption = "Addition"
            dbname.Text = " "
            Screen.MousePointer = vbHourglass
            DATLAB.Caption = pdate
            'SSTab1.Visible = False
            Set adoPrimaryRS = New Recordset
            'adoPrimaryRS.Open "select SLCODE,SLNAME,RC_NO,COLLECTORATE,ABBR,RANGE,DIVISION,ADD1,ADD2,ADD3,CITY,PIN,STATE,COUNTRY,PHONE1,PHONE2,EMAIL,WEBADDR,FAX,BANKADD1,BANKADD2,TNGST,CGST,TNGSTDT,CGSTDT,ECC,PAN,CONTPER,CONTDESG,CONTPHONE,PAY_TERMS,CRDDAYS,CRLIMIT,AREACODE,CARCODE,TELEGRAM,TRN_DEBT,PRTYTYP,BRCODE,TAX_CODE,INSPER from FA_SLMAS  where 1 = 2 ", DB, adOpenStatic, adLockBatchOptimistic 'Ramya
            adoPrimaryRS.Open "select SLCODE,SLNAME,PARTY_TYPE,ABBR,ADD1,ADD2,ADD3,CITY,PIN,STATE,COUNTRY,PHONE1,PHONE2,EMAIL,telegram,WEBADDR,FAX,crlimit,carcode,areacode,pay_terms,crddays,TNGST,CGST,TNGSTDT,CGSTDT,ECC,PAN,contper,contdesg,contphone,prtytyp,BRCODE,paymode,range,division,agent_code,carrier_code,rc_no,collectorate,TINNO,TINDT,state_code ,gststatecode,GSTINNO ,supptype,isactive,email2 from fa_slmas where 1=2", DB, adOpenStatic, adLockBatchOptimistic
            Call ENABLCONTLS
            Call bindcontls
            adoPrimaryRS.AddNew
            txtfields(13).Text = "WWW."
             DB.BeginTrans
            TXname.Text = ""
            vendor.Text = ""
            carrier.Text = ""
            txtfields(35).Text = ""
            txtfields(30).Text = " "
            prtyTXT.Text = ""
            MaskEdBox1(0).Text = "__/__/____"
            MaskEdBox1(1).Text = "__/__/____"
            Call adddelmod(BUTTON)
            Frame4.Enabled = True
            Frame7.Enabled = True
            Buttonframe.Enabled = False
            txtfields(0).Locked = True
            s = ""
            SSTab1.Tab = 0
            Buttonframe.Enabled = False
            Screen.MousePointer = 0
            Call LOOKUPADD
            stbar.Panels(2).Text = "Select the Party Type from the List"
            txtfields(30).Locked = True
            txtfields(24).Locked = True
            prtyTXT.Locked = False
              
Case 1
            'MODIFICATION
            If Record_Exists("FA_SLMAS where 1=2 " & custstr & "") = False Then Exit Sub
            Opt = "mod"
            desc.Caption = "Modification"
            'Screen.MousePointer = 11
            stbar.Panels(2).Text = "Modification"
            'SSTab1.Visible = False
            'Frame3.Visible = True
            Frame4.Enabled = True
            Frame7.Enabled = True
            Call LOOKUPMODIFY
            
            Screen.MousePointer = 0
    
Case 2
'Deletion
            If Record_Exists("FA_SLMAS where 1=2 " & custstr & "") = False Then Exit Sub
            Opt = "del"
            desc.Caption = "Deletion"
            Call LOOKUPDELETE
            
            Screen.MousePointer = 0
            
Case 3
    'Listing
    'Listing
            If Record_Exists("FA_SLMAS where 1=2 " & custstr & "") = False Then Exit Sub
            Set Rs = New Recordset
            Rs.Open "select upper(slcode)'CustomerCode',slname 'Name' from fa_Slmas where 1=2 " & custstr & " order by slcode", DB
            If Rs.BOF Then
               MsgBox "No records found for this month", vbInformation, head
              Exit Sub
            End If
            Set rep = New Report.ReportView
            a = FreeFile
            Dim pg As Integer
            Dim co As Integer
            Dim pl As Integer
            pl = 55         'page length
            pg = 1
            co = 0
            Open "c:\customer.txt" For Output As #a
            Call header(pg, co)
            For I = 1 To Rs.RecordCount
                Print #a, Space(5) + Padr(CStr(Rs(0)), 13, " ") & Padr(CStr(Rs(1)), 55, " ")
                c = c + 1
                    If c > pagelen Then
                        Print #a, Chr(12)
                        pg = pg + 1
                        c = 0
                        Call header(pg, co)
                    End If
                Rs.MoveNext
            Next
            Print #a, Space(5) + String(68, "-")
            Print #a, Chr(12)
            Close #a
            Open "c:\customer.bat" For Output As #a
            Print #a, "cd\"
            Print #a, "c:"
            Print #a, "cd\"
            Print #a, "type customer.txt > prn"
            Close #a
            rep.txtfile = "c:\customer.txt"
            rep.Batfile = "c:\customer.bat"

Case 4
    'Find
            If Record_Exists("FA_SLMAS where 1=2 " & custstr & "") = False Then Exit Sub
            desc.Caption = "Find"
            Buttonframe.Enabled = False
            Call LOOKUPFIND
            Screen.MousePointer = 0
            
            
    Case 5
       'First
       If Record_Exists("FA_SLMAS where 1=2 " & custstr & "") = False Then Exit Sub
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
       If Record_Exists("FA_SLMAS where 1=2 " & custstr & "") = False Then Exit Sub
        desc.Caption = "Query"
        Call disablcontls
        On Error GoTo GoNextError
        If Not adoPrimaryRS.EOF Then
            adoPrimaryRS.MoveNext
            stbar.Panels(2).Text = "Record  " & adoPrimaryRS.AbsolutePosition & " of " & adoPrimaryRS.RecordCount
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
       If Record_Exists("FA_SLMAS where 1=2 " & custstr & "") = False Then Exit Sub
        desc.Caption = "Query"
        Call disablcontls
        On Error GoTo GoPrevError
        If Not adoPrimaryRS.BOF Then
            adoPrimaryRS.MovePrevious
                stbar.Panels(2).Text = "Record  " & adoPrimaryRS.AbsolutePosition & " of " & adoPrimaryRS.RecordCount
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
       If Record_Exists("FA_SLMAS where 1=2 " & custstr & "") = False Then Exit Sub
        desc.Caption = "Query"
        Call disablcontls
        On Error GoTo GoLastError
        adoPrimaryRS.MoveLast
        stbar.Panels(2).Text = "Last Record"
        Call las(BUTTON)
        Exit Sub
GoLastError:
        If err = 3021 Then
            MsgBox " No Records Found", vbCritical, head
        End If
  
Case 9
     'Save
    'Screen.MousePointer = 11
     'desc.Caption = "Query" 'After this mode QUERY WILL BE INVOKED
      
     If Opt = "add" Or Opt = "mod" Then
        
        If txtfields(2).Text = "" Then
            MsgBox "Please Enter Name", vbCritical, head
            txtfields(2).SetFocus
            Exit Sub
        ElseIf txtfields(3).Text = "" Then
            MsgBox "Please Enter Address", vbCritical, head
            txtfields(3).SetFocus
            Exit Sub
        ElseIf txtfields(5).Text = "" Then
            MsgBox "Please Enter AreaCode", vbCritical, head
            txtfields(5).SetFocus
            Exit Sub
        End If
        
                     '30.05
        If Trim(txtfields(70).Text) = "" Then
            MsgBox "Please enter GST StateCode", vbCritical
            Exit Sub
        End If
            
             '30.05
        If Left(Combo1.Text, 1) = "R" And UCase(Left(Combo1.Text, 1)) = "R" Then
            If Trim(txtfields(69).Text) = "" Then
                MsgBox "Please enter GST Number", vbCritical
                SSTab1.Tab = 0
                txtfields(69).SetFocus
                Exit Sub
            End If
        End If
           
        If Left(Combo1.Text, 1) = "" Then
            MsgBox "Please select  the Register Type", vbCritical
            Exit Sub
        End If
           
        If Left(Combo1.Text, 1) = "R" Then
        If Mid(txtfields(69).Text, 3, 10) <> Trim(txtfields(19).Text) Then
            MsgBox "The GSTINNO.3rd char to 12 th char Should be match with PAN No...!"
            SSTab1.Tab = 0
            txtfields(69).SetFocus
            Exit Sub
        End If
           
     
        If Len(txtfields(69)) <> 15 Then
            MsgBox "The GST No. Length should be 15 characters...!"
            SSTab1.Tab = 0
            txtfields(69).SetFocus
            Exit Sub
        End If
     
        If Left(txtfields(69), 2) <> txtfields(70).Text Then
            MsgBox "The first Two digit of GST No. Should be state code...!"
            SSTab1.Tab = 0
            txtfields(69).SetFocus
            Exit Sub
        End If
     End If
        
     End If
     If Opt = "add" Then
        Opt = " "
        adoPrimaryRS("PRTYTYP") = prty
        adoPrimaryRS("supptype") = Left(Combo1.Text, 1)
        adoPrimaryRS("PARTY_TYPE") = prtyTXT.Text
        If MaskEdBox1(0).Text <> "__/__/____" Then
        adoPrimaryRS("TNGSTDT") = MaskEdBox1(0).Text
        End If
        If MaskEdBox1(1).Text <> "__/__/____" Then
                adoPrimaryRS("CGSTDT") = MaskEdBox1(1).Text
        End If
        adoPrimaryRS("AGENT_CODE") = txtfields(29).Text
        adoPrimaryRS("PARTY_TYPE") = prtyTXT.Text
        If MaskEdBox1(2).Text <> "__/__/____" Then
            adoPrimaryRS("TINDT") = MaskEdBox1(2).Text
        End If
        
        adoPrimaryRS("CITY") = txtfields(30).Text
        adoPrimaryRS("state_code") = txtfields(37).Text
        adoPrimaryRS("email2") = txtfields(38).Text
        adoPrimaryRS("isactive") = "Y"
        
        adoPrimaryRS.UpdateBatch adAffectAllChapters
        
        Opt = "add"
        DB.CommitTrans
        MsgBox "Record Saved Successfully", vbInformation, head
     End If
     
     If Opt = "mod" Then
            If MaskEdBox1(0).Text <> "__/__/____" And IsDate(MaskEdBox1(0).Text) = True Then
                        adoPrimaryRS("TNGSTDT") = MaskEdBox1(0).Text
            Else
                        adoPrimaryRS("TNGSTDT") = Null
            End If
            If MaskEdBox1(1).Text <> "__/__/____" And IsDate(MaskEdBox1(1).Text) = True Then
                         adoPrimaryRS("CGSTDT") = MaskEdBox1(1).Text
            Else
                         adoPrimaryRS("CGSTDT") = Null
            End If
            If MaskEdBox1(2).Text <> "__/__/____" Then
                adoPrimaryRS("TINDT") = MaskEdBox1(2).Text
            End If
            adoPrimaryRS("BRCODE") = txtfields(23).Text
            adoPrimaryRS("AGENT_CODE") = txtfields(29).Text
            adoPrimaryRS("PARTY_TYPE") = prtyTXT.Text
            adoPrimaryRS("CITY") = txtfields(30).Text
            adoPrimaryRS("state_code") = txtfields(37).Text
            adoPrimaryRS("gststatecode") = txtfields(70).Text
            adoPrimaryRS("GSTINNO") = txtfields(69).Text
            adoPrimaryRS("supptype") = Left(Combo1.Text, 1)
            
            adoPrimaryRS.UpdateBatch adAffectAllChapters
            DB.CommitTrans
            MsgBox "Record Modified Successfully", vbInformation, head
     End If
     
     If Opt = "del" Then
            On Error GoTo delerr
            a% = MsgBox("Are you sure you want to delete?", vbYesNo, head)
            If a = 6 Then
            Set Rs = New Recordset
            Rs.Open "Select COUNT(*) from fa_cstrn A,IG_RCONTHD B,IG_RBOHD C where  TRNTYPE = 'SA' AND B.DIVCODE =A.DIVCODE AND C.DIVCODE=A.DIVCODE AND A.DIVCODE = '" & Divcode & "' and (A.slcode = '" & txtfields(0).Text & "' OR B.CUST_CODE = '" & txtfields(0).Text & "' OR C.CUST_CODE = '" & txtfields(0).Text & "')", DB, adOpenStatic, adLockBatchOptimistic
            If Rs.EOF = False And Rs(0) > 0 Then
               MsgBox "Cannot delete this customer", vbInformation, head
               Opt = " "
               Call QUERY_MODE
               Exit Sub
            Else
               DB.Execute ("Delete from FA_SLMAS where SLCODE=" & "'" & txtfields(0).Text & "'")
               DB.CommitTrans
               MsgBox "Record Deleted Successfully ", vbInformation, head
            End If
            Else
             DB.CommitTrans
                Screen.MousePointer = 0
                stbar.Panels(2).Text = "Operation Cancelled"
                MsgBox "Operation Cancelled", vbInformation, head
                Opt = " "
                BUTTON(0).Enabled = True
                Call QUERY_MODE
            Exit Sub
            End If
    End If
    Call QUERY_MODE
    
    Call NEWFORM(BUTTON, GSNO)
    Buttonframe.Enabled = True
    BUTTON(0).Enabled = True
    BUTTON(0).SetFocus
    BUTTON(4).Enabled = True
    Screen.MousePointer = 0
delerr:
    If CStr(Mid$(err.Description, InStr(err.Description, "ORA") + 4, 5)) = "02292" Then
        MsgBox "This code cannot be deleted as dependencies exist", vbInformation, head
        Opt = "del"
        BUTTON_Click (10)
    End If
    If err.Number = "-214756" Then
        MsgBox "This code cannot be deleted as dependencies exist", vbInformation, head
        DB.RollbackTrans
        Screen.MousePointer = 0
        Exit Sub
    End If
    If err.Number = -2147217900 Then
        MsgBox "This code cannot be deleted as dependencies exist ", vbInformation, head
        DB.RollbackTrans
        Call QUERY_MODE
        Screen.MousePointer = 0
    End If
        


Case 10
    'desc.Caption = "Query"
    Screen.MousePointer = vbHourglass
    
    'CANCEL
    Select Case Opt
    Case "mod"
        DB.RollbackTrans
        Opt = ""
    Case "add"
        DB.RollbackTrans
        Opt = ""
    Case "del"
        DB.RollbackTrans
        Opt = ""
    End Select
    SSTab1.Tab = 0
    stbar.Panels(2).Text = "Opearation Cancelled"
    Call QUERY_MODE
    BUTTON(0).SetFocus
    'calling cancl procedure from module
    Call cancl(BUTTON, 2)
    BUTTON(4).Enabled = True
    Screen.MousePointer = vbArrow
Case 11
    'EXIT
    Unload Me
End Select
Exit Sub
deler:
If err = -2147217900 Or 438 Then
        MsgBox "This Sub Ledger code cannot be deleted as dependencies exist", vbCritical, head & " Deletion Message"
        DB.RollbackTrans
        Opt = ""
        Call BUTTON_Click(10)
        Screen.MousePointer = 0
End If
End Sub

Private Sub DTPicker1_CloseUp(Index As Integer)

On Error GoTo DTPicker1_CloseUp_Error

Select Case Index
    Case 0 To 2
            MaskEdBox1(Index).Text = Format(DTPicker1(Index).value, "DD/MM/YYYY")
End Select

Exit Sub
DTPicker1_CloseUp_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure DTPicker1_CloseUp of Form frmCustomer", vbInformation, head

End Sub

Private Sub Form_Load()
On Error GoTo Form_Load_Error

  Set DB = New Connection
  DB.CursorLocation = adUseClient
  DB.Open "Provider=MSDATASHAPE;" & connectstring
  Call NEWFORM(BUTTON, GSNO)
  Frame3.Visible = False
  DATLAB.Caption = pdate
  desc.Caption = "Query"
  stbar.Panels(1).Text = head
  Call bindcontls
  Call getCusttype
  Call QUERY_MODE
  Call getBrokertype
  Call getAgenttype
  
BUTTON(0).ToolTipText = "Add (Ctrl A)"
BUTTON(1).ToolTipText = "Modify (Ctrl M)"
BUTTON(2).ToolTipText = "Delete (Ctrl D)"
BUTTON(3).ToolTipText = "List (Ctrl L)"
BUTTON(4).ToolTipText = "Find (Ctrl F)"
BUTTON(5).ToolTipText = "First Record (Ctrl Left)"
BUTTON(6).ToolTipText = "Next Record (Ctrl Down)"
BUTTON(7).ToolTipText = "Previous Record (Ctrl Up)"
BUTTON(8).ToolTipText = "Last Record (Ctrl Right)"
BUTTON(9).ToolTipText = "Save (Ctrl S)"
BUTTON(10).ToolTipText = "Cancel (Ctrl BackSpace)"
BUTTON(11).ToolTipText = "Exit (Ctrl Q)"
    
    txtfields(0).BackColor = &HC0FFFF
    txtfields(2).BackColor = &HC0FFFF
    txtfields(3).BackColor = &HC0FFFF
    txtfields(4).BackColor = &HC0FFFF
    txtfields(5).BackColor = &HC0FFFF
    txtfields(19).BackColor = &HC0FFFF
    txtfields(69).BackColor = &HC0FFFF
    txtfields(70).BackColor = &HC0FFFF
    vendor.BackColor = &HC0FFFF
    
Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form frmCustomer", vbInformation, head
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
    ''    Call BUTTON_Click(12)
    ElseIf KeyCode = vbKeyY And Shift = 2 Then
    ''    Call BUTTON_Click(13)
    End If


Exit Sub
Form_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_KeyDown of Form frmCustomer", vbInformation, head
End Sub

Private Sub Form_Resize()
On Error Resume Next
stbar.Panels(2).Width = Me.Width - (stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Form_Unload_Error

  Screen.MousePointer = vbDefault

Exit Sub
Form_Unload_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Unload of Form frmCustomer", vbInformation, head
End Sub

Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
  On Error Resume Next
  If Opt <> "add" Then
    If Not (adoPrimaryRS.EOF Or adoPrimaryRS.BOF) Then
    
    If Not IsNull(adoPrimaryRS("tngstdt")) Then
         MaskEdBox1(0).Text = Format(adoPrimaryRS("tngstdt"), "DD/MM/YYYY")
    Else
        MaskEdBox1(0).Text = "__/__/____"
    End If
    
    If Not IsNull(adoPrimaryRS("cgstdt")) Then
         MaskEdBox1(1).Text = Format(adoPrimaryRS("cgstdt"), "DD/MM/YYYY")
    Else
            MaskEdBox1(1).Text = "__/__/____"
    End If
    
    If Not IsNull(adoPrimaryRS("TINdt")) Then
         MaskEdBox1(2).Text = Format(adoPrimaryRS("TINdt"), "DD/MM/YYYY")
    Else
        MaskEdBox1(2).Text = "__/__/____"
    End If
    
    If Not IsNull(adoPrimaryRS("areacode")) Then
        Set Rs = New Recordset
        Rs.Open "select name from ig_Area where area_code='" & adoPrimaryRS("areacode") & "' ", DB, adOpenStatic
        If Rs.RecordCount > 0 Then
           txtfields(30).Text = Rs("name")
        End If
    Else
        If Not IsNull(adoPrimaryRS("City")) Then
           txtfields(30).Text = adoPrimaryRS("City")
        Else
            txtfields(30).Text = ""
        End If
    End If
    
    If Not IsNull(adoPrimaryRS("BRCODE")) Then
        Set rs1 = New Recordset
        rs1.Open "select slname from fa_slmas where slCODE='" & adoPrimaryRS("BRCODE") & "' ", DB, adOpenStatic
        If rs1.RecordCount > 0 Then
             dbname.Text = rs1("slname")
             txtfields(23).Text = adoPrimaryRS("BRCODE")
        End If
    Else
            dbname.Text = ""
            txtfields(23).Text = ""
            
        
    End If
    
    If Not (IsNull(adoPrimaryRS("PARTY_TYPE")) Or Trim(adoPrimaryRS("PARTY_TYPE")) = "") Then
        Set rs1 = New Recordset
        rs1.Open "SELECT DESCRIPTION FROM IG_CUSTTYPE WHERE CUST_TYPE='" & adoPrimaryRS("PARTY_TYPE") & "'", DB, adOpenDynamic, adLockBatchOptimistic
        If rs1.RecordCount > 0 Then
            txtfields(35).Text = rs1(0)
            prtyTXT.Text = adoPrimaryRS("PARTY_TYPE")
        End If
    Else
        txtfields(35).Text = ""
        prtyTXT.Text = ""
    End If
    If (IsNull(adoPrimaryRS("AGENT_CODE"))) Or Trim(adoPrimaryRS("agent_code")) <> "" Then
        If Trim(adoPrimaryRS("agent_code")) <> "" Then
            Set rs1 = New Recordset
            rs1.Open "select slname from fa_slmas where SLCODE='" & adoPrimaryRS("AGENT_CODE") & "' ", DB, adOpenDynamic, adLockBatchOptimistic
            If rs1.RecordCount > 0 Then
                txtfields(24).Text = rs1("slname")
                txtfields(29).Text = adoPrimaryRS("AGENT_CODE")
            End If
        End If
    Else
            txtfields(24).Text = ""
            txtfields(29).Text = ""
    End If
    
    If Not IsNull(adoPrimaryRS("CARRIER_CODE")) Then
        Set rs1 = New Recordset
        rs1.Open "select name from ig_carrier where CARRIER_CODE='" & adoPrimaryRS("CARRIER_CODE") & "' ", DB, adOpenDynamic, adLockBatchOptimistic
        If rs1.RecordCount > 0 Then
             carrier.Text = rs1("name")
        End If
    Else
            carrier.Text = ""
            'TXTFIELDS(25).Text = ""
    End If
    
    Set vendor.DataSource = adoPrimaryRS
    Set TXname.DataSource = adoPrimaryRS
    Call bindcontls
End If
End If


End Sub

Public Sub bindcontls()
On Error Resume Next
  Dim otext As TextBox
  'Binding  the text boxes to the data source
  For Each otext In Me.txtfields
    Set otext.DataSource = adoPrimaryRS
   Next
  Set prtyTXT.DataSource = adoPrimaryRS
End Sub

Public Sub ENABLCONTLS()
Dim tb As TextBox
On Error GoTo ENABLCONTLS_Error

For Each tb In Me.txtfields
    tb.Locked = False
Next
  txtfields(37).Locked = True
Exit Sub
ENABLCONTLS_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ENABLCONTLS of Form frmCustomer", vbInformation, head
End Sub
Public Sub disablcontls()
On Error Resume Next
Dim tb As TextBox
For Each tb In Me.txtfields
    tb.Locked = True
Next
End Sub

 
Private Sub lovcancel_Click()
On Error GoTo lovcancel_Click_Error

Buttonframe.Enabled = True
SSTab1.Visible = True
Frame3.Visible = False
If (Opt = "add" Or Opt = "mod") And (Ksldesc1.listfield1 <> "SlCoDe") Then
Select Case Ksldesc1.listfield1
Case "SlCode"
    If listlb.Caption = "BROKER LISTING" Then
        txtfields(29).SetFocus
'    Else
 '       Call BUTTON_Click(10)
    End If
    If listlb.Caption = "AGENT LISTING" Then
        txtfields(14).SetFocus
    Else
       Call BUTTON_Click(10)
    End If
    
Case "PRTYTYP"
    Call BUTTON_Click(10)
Case "CUST_TYPE"
      prtyTXT.Text = ""
      txtfields(35).Text = ""
      txtfields(3).SetFocus
Case "AREA_CODE"
      txtfields(5).Text = ""
      txtfields(30).Text = ""
      txtfields(8).SetFocus
Case "CARRIER_CODE"
      txtfields(25).Text = ""
      carrier.Text = ""
      txtfields(16).SetFocus
End Select

Else
 Call BUTTON_Click(10)
 BUTTON(0).SetFocus
End If

Exit Sub
lovcancel_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovcancel_Click of Form frmCustomer", vbInformation, head

End Sub

Private Sub lovok_Click()
On Error GoTo lovok_Click_Error

SSTab1.Visible = True
Dim Rs As Recordset
Frame3.Visible = False
Buttonframe.Enabled = True
If (Opt = "add" Or Opt = "mod") And Ksldesc1.listfield1 <> "SlCoDe" Then
    FLG = "n"
Select Case Ksldesc1.listfield1
    
        Case "PRTYTYP"
        
            prty = Ksldesc1.Code
'            prtyTXT.Text = Ksldesc1.code
'            txtfields(35).Text = Ksldesc1.Description
            txtfields(2).SetFocus
            
    Case "AREA_CODE"
           txtfields(5).Text = Ksldesc1.Code
           txtfields(30).Text = Ksldesc1.Description
           txtfields(8).SetFocus
          Exit Sub
    Case "CARRIER_CODE"
          If listlb.Caption = "CARRIER LISTING" Then
          txtfields(25).Text = Ksldesc1.Code
          carrier.Text = Ksldesc1.Description
          
          Call txtFields_Validate(25, False)
          
          
          txtfields(16).SetFocus
          End If
    
    Case "CUST_TYPE"
            prtyTXT.Text = Ksldesc1.Code
            txtfields(35).Text = Ksldesc1.Description
            txtfields(3).SetFocus
            
    Case "SLCODE"
            If listlb.Caption = "BROKER LISTING" Then
                txtfields(23).Text = Ksldesc1.Code
                dbname.Text = Ksldesc1.Description
                txtfields(29).SetFocus
                End If
            If listlb.Caption = "AGENT LISTING" Then
               txtfields(29).Text = Ksldesc1.Code
               txtfields(24).Text = Ksldesc1.Description
               txtfields(14).SetFocus
            End If
    End Select
    
'        Set rs = New Recordset
'        rs.Open "SELECT PRTYHEAD FROM FA_PRTY WHERE PRTYTYP = '" & prty & "'", db, adOpenStatic, adLockBatchOptimistic
'        If Not rs.BOF Then
'            prtyTXT.Text = rs(0)
'        End If
        prtyTXT.Locked = False
        stbar.Panels(2).Text = "Please Enter the SLname"
        Frame3.Visible = False
        End If

If Opt = "mod" And Ksldesc1.listfield1 = "SlCode" Then
      SSTab1.Enabled = True
      Set adoPrimaryRS = New Recordset
      adoPrimaryRS.Open "select SLCODE,SLNAME,PARTY_TYPE,ABBR,ADD1,ADD2,ADD3,CITY,PIN,STATE,COUNTRY,PHONE1,PHONE2,EMAIL,telegram,WEBADDR,FAX,crlimit,carcode,areacode,pay_terms,crddays,TNGST,CGST,TNGSTDT,CGSTDT,ECC,PAN,contper,contdesg,contphone,prtytyp,BRCODE,paymode,range,division,agent_code,carrier_code,rc_no,collectorate,TINNO,gststatecode,GSTINNO,email2   from fa_slmas where slcode='" & Trim(Ksldesc1.Code) & "'", DB, adOpenDynamic, adLockBatchOptimistic
      'adoPrimaryRS.Open "select S.SLCODE,S.AGENT_CODE,S.DIVISION,S.RANGE,S.RC_NO,S.CARRIER_CODE,S.COLLECTORATE,S.SLNAME,S.ABBR,S.CARRIER_CODE,S.AGENT_CODE,S.ADD1,S.ADD2,S.ADD3,S.CITY,S.PIN,S.STATE,S.COUNTRY,S.PHONE1,S.PHONE2,S.EMAIL,S.WEBADDR,S.FAX,S.CRLIMIT,S.TNGST,S.CGST,S.TNGSTDT,S.CGSTDT,S.ECC,S.PAN,S.CONTPER,S.CONTDESG,S.CONTPHONE,S.PRTYTYP,S.PAY_TERMS,S.CRDDAYS,S.CRLIMIT,S.TELEGRAM,S.TRN_DEBT,P.PRTYHEAD,S.BRCODE,S1.SLNAME DBNAME,s.INSPER,P.GLCODE,s.areacode,s.CARCODE,s.TAX_CODE from FA_SLMAS S,FA_PRTY P, FA_SLMAS S1 WHERE S.PRTYTYP *= P.PRTYTYP and s.BRCODE *= s1.slcode   and s.slcode='" & Trim(Ksldesc1.code) & "'", DB, adOpenDynamic, adLockBatchOptimistic
      Call bindcontls
      stbar.Panels(2).Text = "Modification"
      Call ENABLCONTLS
      txtfields(3).SetFocus
      
End If

If Opt = "del" And Ksldesc1.listfield1 = "SlCoDe" Then
      Set adoPrimaryRS = New Recordset
      adoPrimaryRS.Open "select SLCODE,SLNAME,PARTY_TYPE,ABBR,ADD1,ADD2,ADD3,CITY,PIN,STATE,COUNTRY,PHONE1,PHONE2,EMAIL,telegram,WEBADDR,FAX,crlimit,carcode,areacode,pay_terms,crddays,TNGST,CGST,TNGSTDT,CGSTDT,ECC,PAN,contper,contdesg,contphone,prtytyp,BRCODE,paymode,range,division,agent_code,carrier_code,rc_no,collectorate,email2  from fa_slmas where slcode='" & Trim(Ksldesc1.Code) & "'", DB, adOpenDynamic, adLockBatchOptimistic
      Call bindcontls
      stbar.Panels(2).Text = "Choose SAVE or CANCEL Button"
End If


Exit Sub
lovok_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovok_Click of Form frmCustomer", vbInformation, head

End Sub

Private Sub optcan_Click()
On Error GoTo ENDP
Frame3.Visible = False
DB.RollbackTrans
ENDP:
SSTab1.Visible = True
Buttonframe.Enabled = True
Call QUERY_MODE
End Sub

Private Sub optok_Click()
End Sub


Private Sub MaskEdBox1_Validate(Index As Integer, Cancel As Boolean)
On Error GoTo MaskEdBox1_Validate_Error

If Opt = "add" Or Opt = "mod" Then
     If Index = 0 Or 1 Then
         If Not MaskEdBox1(Index).Text = "__/__/____" Then
             If IsDate(MaskEdBox1(Index).Text) = True Then
                         If CDate(MaskEdBox1(Index).Text) > pdate Then
                            MsgBox "Date must be earlier or equal to Current Date", vbInformation, head
                            MaskEdBox1(Index).Text = "__/__/____"
                            MaskEdBox1(Index).SetFocus
                         End If
              ElseIf IsDate(MaskEdBox1(Index).Text) = False Then
                   MsgBox "Please Enter valid date", vbInformation, head
                   MaskEdBox1(Index).Text = "__/__/____"
                   Cancel = True
                   MaskEdBox1(Index).SetFocus
             End If
         End If
        End If
    End If

Exit Sub
MaskEdBox1_Validate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure MaskEdBox1_Validate of Form frmCustomer", vbInformation, head

End Sub

Private Sub prtyTXT_GotFocus()
'        If Record_Exists("IG_CUSTTYPE", "No Record Found in Customer Type") = False Then Exit Sub
'        Frame3.Visible = True
'        SSTab1.Visible = False
'        Frame3.ZOrder
'        stbar.Panels(2).Text = "D-DOMESTIC, E - EXPORT, C-CONSIGNMENT, T-DEPOT, P-PROCESS, J-JOB WORK(CONVERSION)"
'        listlb.Caption = "PARTY TYPE LISTING"
'        Ksldesc1.conn = connectstring
'        Ksldesc1.Table = "IG_CUSTTYPE"
'        Ksldesc1.listfield1 = "CUST_TYPE"
'        Ksldesc1.listfield2 = "DESCRIPTION"
'        Ksldesc1.SetFocus
End Sub

Private Sub Command1_Click()
On Error GoTo Command1_Click_Error

Screen.MousePointer = 11
Buttonframe.Enabled = True
Frame6.Visible = False
SSTab1.Visible = True
Call QUERY_MODE
BUTTON(0).SetFocus
Screen.MousePointer = 0

Exit Sub
Command1_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Command1_Click of Form frmCustomer", vbInformation, head
End Sub

Private Sub Command2_Click()
On Error GoTo Command2_Click_Error

    Screen.MousePointer = 11
    Set adoPrimaryRS = New Recordset
'    adoPrimaryRS.Open "select S.SLCODE,S.SLNAME,S.ABBR,S.ADD1,S.ADD2,S.ADD3,S.CITY,S.PIN,S.STATE,S.COUNTRY,S.PHONE1,S.PHONE2,S.EMAIL,S.WEBADDR,S.FAX,S.CRLIMIT,S.BANKADD1,S.BANKADD2,S.TNGST,S.CGST,S.TNGSTDT,S.CGSTDT,S.ECC,S.PAN,S.CONTPER,S.CONTDESG,S.CONTPHONE,S.PRTYTYP,S.PAY_TERMS,S.CRDDAYS,S.CRLIMIT,S.AREACODE,S.CARCODE,S.TELEGRAM,S.TRN_DEBT,P.PRTYHEAD,S.BRCODE,S1.SLNAME DBNAME,S.TAX_CODE,s.INSPER , P.GLCODE from FA_SLMAS S,FA_PRTY P,FA_SLMAS S1 WHERE S.slcode = '" & DataCombo1.Text & "' and S.PRTYTYP *= P.PRTYTYP and s.BRCODE *= s1.slcode Order by s1.SLCODE ", DB, adOpenStatic, adLockBatchOptimistic
    adoPrimaryRS.Open "select SLCODE,SLNAME,PARTY_TYPE,ABBR,ADD1,ADD2,ADD3,CITY,PIN,STATE,COUNTRY,PHONE1,PHONE2,EMAIL,telegram,WEBADDR,FAX,crlimit,carcode,areacode,pay_terms,crddays,TNGST,CGST,TNGSTDT,CGSTDT,ECC,PAN,contper,contdesg,contphone,prtytyp,BRCODE,paymode,range,division,agent_code,carrier_code,rc_no,collectorate,gststatecode,GSTINNO,email2  from fa_slmas where slname='" & Trim(DataCombo1.Text) & "'", DB, adOpenDynamic, adLockBatchOptimistic
    Call bindcontls
    Screen.MousePointer = 0
    Frame6.Visible = False
    Buttonframe.Enabled = True
    SSTab1.Visible = True
    BUTTON(0).Enabled = False
    BUTTON(1).Enabled = False
    BUTTON(2).Enabled = False
    BUTTON(3).Enabled = False
    BUTTON(4).Enabled = False
    BUTTON(5).Enabled = False
    BUTTON(6).Enabled = False
    BUTTON(7).Enabled = False
    BUTTON(8).Enabled = False
    BUTTON(9).Enabled = False
    BUTTON(10).Enabled = True
    BUTTON(10).SetFocus

Exit Sub
Command2_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Command2_Click of Form frmCustomer", vbInformation, head
End Sub

Private Sub prtyTXT_LostFocus()
On Error GoTo prtyTXT_LostFocus_Error

If Frame3.Visible = True Then Ksldesc1.SetFocus

Exit Sub
prtyTXT_LostFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure prtyTXT_LostFocus of Form frmCustomer", vbInformation, head

End Sub

Private Sub prtyTXT_Validate(Cancel As Boolean)
On Error GoTo prtyTXT_Validate_Error

    If Opt = "add" Or Opt = "mod" Then
        If Record_Exists("IG_CUSTTYPE", "No Record Found in Customer Type") = False Then Exit Sub
        If Trim(prtyTXT.Text) <> "" Then
            Set rs1 = New Recordset
            rs1.Open "select CUST_TYPE,description from ig_custtype where cust_type = '" & Trim(prtyTXT.Text) & "'", DB, adOpenStatic
            If rs1.RecordCount > 0 Then
                prtyTXT.Text = rs1("cust_type")
                txtfields(35).Text = rs1("description")
                txtfields(3).SetFocus
                Exit Sub
            Else
                stbar.Panels(2).Text = "D-DOMESTIC, E - EXPORT, C-CONSIGNMENT, T-DEPOT, P-PROCESS, J-JOB WORK(CONVERSION)"
'                listlb.Caption = "CUSTOMER  TYPE LISTING"
'                Ksldesc1.conn = connectstring
'                Ksldesc1.Table = "IG_CUSTTYPE"
'                Ksldesc1.listfield1 = "CUST_TYPE"
'                Ksldesc1.listfield2 = "DESCRIPTION"
'                Frame3.Visible = True
'                SSTab1.Visible = False
'                Frame3.ZOrder
'                Ksldesc1.SetFocus
                 Call LOOKUPCUST_TYPE
            End If
        End If
    End If

Exit Sub
prtyTXT_Validate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure prtyTXT_Validate of Form frmCustomer", vbInformation, head
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
On Error GoTo SSTab1_Click_Error

If PreviousTab = 1 Then
    'to retrieve the opening and month balances for the party
    If adoPrimaryRS.RecordCount = 0 Then
        Exit Sub
    End If
End If

Exit Sub
SSTab1_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure SSTab1_Click of Form frmCustomer", vbInformation, head
End Sub



Private Sub txtfields_Change(Index As Integer)
On Error GoTo txtfields_Change_Error

    If Opt = "add" Or Opt = "mod" Then
        Set rs1 = New Recordset
        ''RS1.Open "select a.area_code,a.name,b.name,c.name from ig_area a,ig_state B,ig_country C where a.area_code = '" & Trim(txtfields(5).Text) & "' and b.state_code = a.state_code and c.country_code = a.country_code", DB, adOpenStatic
        rs1.Open "select a.area_code,a.name,b.name,c.name,a.state_code from ig_area a,ig_state B,ig_country C where a.area_code = '" & Trim(txtfields(5).Text) & "' and b.state_code = a.state_code and c.country_code = a.country_code", DB, adOpenStatic
        If rs1.RecordCount > 0 Then
            txtfields(6).Text = rs1(2)
            txtfields(7).Text = rs1(3)
            txtfields(37).Text = rs1("state_code")
        End If
        '"select a.area_code,a.name,b.name,c.name from ig_area a,ig_state B,ig_country C where a.area_code = '" & Trim(txtFields(5).Text) & "' and b.state_code = a.state_code and c.country_code = a.country_code"
    End If

Exit Sub
txtfields_Change_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_Change of Form frmCustomer", vbInformation, head
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
On Error GoTo txtFields_GotFocus_Error

Global_SetFocusColor txtfields(Index), True

If Opt = "add" Or Opt = "mod" Then
    Select Case Index
  
  Case 5
        If Record_Exists("IG_AREA", "No Records in Area Master") = False Then Exit Sub
    Case 13
        txtfields(13).SelStart = Len(txtfields(13).Text)
    Case 23
        'If Record_Exists("FA_SLMAS WHERE prtytyp LIKE 'C%'") = False Then Exit Sub
        
    Case 25
        If Record_Exists("IG_CARRIER") = False Then Exit Sub
        
    Case 29
        'If Record_Exists("FA_SLMAS WHERE prtytyp LIKE 'C%'") = False Then Exit Sub
        
    Case 31
        
    End Select
End If
If Opt = "add" Or Opt = "mod" Then
If Index < 14 Or Index = 34 Or Index = 32 Then
   If Index = 1 Then
      stbar.Panels(2).Text = "Enter the  Abbrevation in maximum of 5 character"
      ElseIf Index = 2 Then stbar.Panels(2).Text = "Enter the slname in maximum of 40 characters "
      ElseIf Index = 3 Or Index = 4 Or Index = 34 Then stbar.Panels(2).Text = "Enter the address in maximum of 50 characters"
     ' ElseIf Index = 5 Then stbar.Panels(2).Text = "Enter the areacode in maximum of 3 characters "
      ElseIf Index = 6 Then stbar.Panels(2).Text = "Enter the state in maximum of 25 characters "
      ElseIf Index = 7 Then stbar.Panels(2).Text = "Enter the country in maximum of 30 characters"
      ElseIf Index = 8 Then stbar.Panels(2).Text = "Enter the pincode in maximum of 6 characters"
      ElseIf Index = 9 Then stbar.Panels(2).Text = "Enter the phone numbers in maximum of 20 characters"
      ElseIf Index = 10 Then stbar.Panels(2).Text = "Enter the phone numbers in maximum of 20 characters"
      ElseIf Index = 11 Then stbar.Panels(2).Text = "Enter the fax in maximum of 20 characters"
      ElseIf Index = 12 Then stbar.Panels(2).Text = "Enter the email address in maximum of 30 characters"
      ElseIf Index = 13 Then stbar.Panels(2).Text = "Enter the webaddress in maximum of 40 characters"
      ElseIf Index = 32 Then stbar.Panels(2).Text = "Enter the telegram in maximum of 20 characters"
   End If
End If 'for Index < 14 Or Index = 34
If Index < 34 And Index <> 23 And Index <> 34 And Index <> 32 Then
   If Index = 14 Then
   stbar.Panels(2).Text = "Enter the TNGST No.in maximum of 30 characters"
      ElseIf Index = 16 Then stbar.Panels(2).Text = "Enter the collectrate in maximum of 30 characters"
      ElseIf Index = 15 Then stbar.Panels(2).Text = "Enter the CST No. in maximum of 30 characters "
      ElseIf Index = 17 Then stbar.Panels(2).Text = "Enter RC.NO. in maximum of 30 characters"
      ElseIf Index = 18 Then stbar.Panels(2).Text = "Enter ECC No. in maximum of 20 characters"
      ElseIf Index = 19 Then stbar.Panels(2).Text = "Enter the PAN No. in maximum of 20 characters"
      ElseIf Index = 20 Then stbar.Panels(2).Text = "Enter the  phone in maximum of 30 characters"
      ElseIf Index = 21 Then stbar.Panels(2).Text = "Enter the  Designation in maximum of 30 characters"
      ElseIf Index = 22 Then stbar.Panels(2).Text = "Enter the Contact Person name in maximum of 30 characters"
      ElseIf Index = 24 Then stbar.Panels(2).Text = "Select the area from the List"
      'ElseIf Index = 25 Then stbar.Panels(2).Text = a & " Carrier of " & txtfields(2).Text
      ElseIf Index = 26 Then stbar.Panels(2).Text = "Enter the Payment Terms in maximum of 70 characters"
      ElseIf Index = 27 Then stbar.Panels(2).Text = "Enter the Credit Days"
      ElseIf Index = 28 Then stbar.Panels(2).Text = "Enter  the Credit Limit"
      ElseIf Index = 33 Then stbar.Panels(2).Text = "Enter the range in maximum of 50 characters"
      ElseIf Index = 31 Then stbar.Panels(2).Text = "Enter the division in maximum of 50 characters"
      
  End If
End If ' IfIndex < 34 And Index <> 23 And Index <> 34 And Index <> 32
End If

Exit Sub
txtFields_GotFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields_GotFocus of Form frmCustomer", vbInformation, head
      
End Sub

Private Sub txtfields_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo txtfields_KeyDown_Error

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
      ''  Call BUTTON_Click(12)
    ElseIf KeyCode = vbKeyY And Shift = 2 Then
    ''    Call BUTTON_Click(13)
    End If


Exit Sub
txtfields_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_KeyDown of Form frmCustomer", vbInformation, head

End Sub

Private Sub TXTFIELDS_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo TXTFIELDS_KeyPress_Error

Select Case Index
Case 19
   Call ToUpCase(txtfields(Index), KeyAscii)
    Call ToAlphaNumber(txtfields(Index), 10, KeyAscii)
Case 1, 21
   Call ToUpCase(txtfields(Index), KeyAscii)
   Call ToAlpha_NoSp(txtfields(Index), 5, KeyAscii)
Case 2
        If Len(txtfields(2).Text) < 1 Then
            ToAlpha txtfields(2), 60, KeyAscii
        Else
            ToAlphaNumbernew txtfields(2), 60, KeyAscii
        End If
Case 13
        If Len(txtfields(13).Text) >= 4 Then
        ToAlphaNumberweb txtfields(13), 40, KeyAscii
        Else
        KeyAscii = 0
        End If
Case 18
    Call ToAlphanumNoSp(txtfields(Index), 20, KeyAscii)
Case 16
    Call ToAlphanumNoSp(txtfields(Index), 25, KeyAscii)

Case 12
         Call ToEmailId(txtfields(Index), 20, KeyAscii)
Case 3, 4, 34
        If Index = 4 And Len(txtfields(3).Text) = 0 Then KeyAscii = 0
        If Index = 34 And Len(txtfields(4).Text) = 0 Then KeyAscii = 0
        
         Call ToUpCase(txtfields(Index), KeyAscii)
        If Len(txtfields(Index)) < 50 Then
            If Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
                (KeyAscii >= 97 And KeyAscii <= 122) Or KeyAscii = 40 Or KeyAscii = 41 Or (KeyAscii >= 44 And KeyAscii <= 46) Or _
                KeyAscii = 32 Or KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 35 Or KeyAscii = 38 Or KeyAscii = 51 Or KeyAscii = 13 _
                Or (KeyAscii >= 49 And KeyAscii <= 57)) Then
                KeyAscii = 0
            End If
        Else
            KeyAscii = 0
        End If
Case 36, 15, 14
    tonumary txtfields, 15, KeyAscii, Index
Case 27
        If Index = 27 Then
            If Not ((KeyAscii >= 47 And KeyAscii <= 57) Or KeyAscii = 8 Or KeyAscii = 9) Then
                KeyAscii = 0
            Else
                ToNum txtfields(Index), 2, KeyAscii
            End If
        Else
            tonumary txtfields, 10, KeyAscii, Index
        End If
Case 9, 10, 20
      Call ToAlphanumPhone(txtfields(9), 20, KeyAscii)
Case 27
    ToNum txtfields(Index), 10, KeyAscii
Case 28
    tonumary txtfields, 10, KeyAscii, Index
Case 31, 33
    Call ToAlphaNumber(txtfields(Index), 50, KeyAscii)
Case 8
   If Len(txtfields(8).Text) = 3 And KeyAscii <> 8 Then
       iKeyAscii = KeyAscii
       KeyAscii = 0
       KeyAscii = 32
       SendKeys Chr(iKeyAscii)
    Else
       Call ToNumNew(txtfields(8), 7, KeyAscii)
    End If
    
Case 19
    Call ToAlphaNumber(txtfields(Index), 10, KeyAscii)
'08.06
Case 69
        Call ToUpCase(txtfields(Index), KeyAscii)
        If (Len(txtfields(Index).Text)) < 2 Then
        If Not (KeyAscii >= 48 And KeyAscii <= 57) Then
        If Left(Combo1.Text, 1) = "R" Then
        If KeyAscii <> 8 Then
            MsgBox "First two characters of GST Number should be numeric", vbInformation, head
            KeyAscii = 0
        End If
        End If
        End If
        End If
        
        
        If (Len(txtfields(Index).Text)) >= 2 And (Len(txtfields(Index).Text)) < 7 Then
        If Not ((KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122)) Then
        If KeyAscii <> 8 Then
            MsgBox "Third character to Seventh character of GST Number should be Alphabet", vbInformation, head
            KeyAscii = 0
        End If
        End If
        End If
        
        If (Len(txtfields(Index).Text)) >= 7 And (Len(txtfields(Index).Text)) < 11 Then
        If Not ((KeyAscii >= 48 And KeyAscii <= 57)) Then
        If KeyAscii <> 8 Then
            MsgBox "Eigth character to Eleventh character of GST Number should be Numeric", vbInformation, head
            KeyAscii = 0
        End If
        End If
        End If
        If (Len(txtfields(Index).Text)) >= 11 And (Len(txtfields(Index).Text)) < 15 Then
        'If Not ((KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122)) Then
'        If KeyAscii <> 8 Then
'            MsgBox "Twelth to Fifteenth character of GST Number should be Alphabet", vbInformation, head
'            'KeyAscii = 0
'        End If
        'End If
        'Call ToAlphaNumber(TXTFIELDS(Index), 8, KeyAscii)
        End If
       
            
    
End Select
Exit Sub
TXTFIELDS_KeyPress_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_KeyPress of Form frmCustomer", vbInformation, head

End Sub


Private Sub txtfields_LostFocus(Index As Integer)
On Error GoTo txtfields_LostFocus_Error


Global_SetFocusColor txtfields(Index), False
    txtfields(0).BackColor = &HC0FFFF
    txtfields(2).BackColor = &HC0FFFF
    txtfields(3).BackColor = &HC0FFFF
    txtfields(4).BackColor = &HC0FFFF
    txtfields(5).BackColor = &HC0FFFF
    txtfields(19).BackColor = &HC0FFFF
    txtfields(69).BackColor = &HC0FFFF
    txtfields(70).BackColor = &HC0FFFF
    vendor.BackColor = &HC0FFFF
    
    
If Frame3.Visible = True Then Ksldesc1.SetFocus
Dim Rs As Recordset
Dim s As String
Dim T As String
If FLG = "n" Then
If Opt = "add" Or Opt = "mod" Then
If Index = 2 Then
    txtfields(2).Text = Trim(txtfields(2).Text)
    
End If
If Index = 12 Then
If Len(txtfields(12).Text) > 0 Then
    If InStr(txtfields(12), Chr(64)) = 0 And InStr(txtfields(12), Chr(62)) = 0 Then
        MsgBox "Please Enter Valid E-Mail Id ", vbInformation, head
        txtfields(12).SetFocus
        Exit Sub
    End If
End If
End If
If Index = 20 Then
  SSTab1.Tab = 1
  txtfields(23).SetFocus
End If
If Index = 33 Then
    SSTab1.Tab = 0
    If Opt = "add" Or Opt = "mod" Then
    BUTTON(9).SetFocus
    stbar.Panels(2).Text = "Choose either SAVE or CANCEL Button"
    End If
End If
End If
If Opt = "add" Or Opt = "mod" Then
If Not (txtfields(Index).Text = "") Then
    txtfields(Index).Text = UCase(txtfields(Index).Text)
End If
'If Index = 16 Or Index = 17 Then
'   If Not (IsDate(TXTFIELDS(Index)) Or TXTFIELDS(Index).Text = "") Then
'        MsgBox " Invalid date" & Chr(13) & " Enter date in this format - '15/08/1947'", vbCritical, head
'        TXTFIELDS(Index).Text = ""
'        TXTFIELDS(Index).SetFocus
'        Exit Sub
'   End If
'End If
Select Case Index
Case 1
    'abbr.Text = txtfields(1).Text
    
    stbar.Panels(2).Text = "Please Click here to Select a Broker else Press TAB"
Case 12
Case 2
    If txtfields(2).Text = "" Then
        MsgBox "Please Enter Name", vbInformation, head
        'txtfields(2).SetFocus
        Exit Sub
    Else
       'txtfields(1).SetFocus
        Exit Sub
    End If
    If txtfields(0).Text = "" And Not txtfields(2).Text = "" Then
        
        Set Rs = New Recordset
        s = Mid$(txtfields(2).Text, 1, 1)
        s = prty & s
        Rs.Open "select max(CAST(substring(slcode,4,7) AS NUMERIC)) from FA_SLMAS where slcode like '" & s & "%' ", DB, adOpenStatic, adLockBatchOptimistic
        
        If Not (Rs.BOF Or IsNull(Rs(0))) Then
            If Val(Rs(0)) < 9 Then
                txtfields(0).Text = s & "00" & Val(Rs(0)) + 1
            ElseIf Val(Rs(0)) < 99 Then
                txtfields(0).Text = s & "0" & Val(Rs(0)) + 1
            Else
                txtfields(0).Text = s & Val(Rs(0)) + 1
            End If
        Else
            txtfields(0).Text = s & "001"
        End If
        Dim rsins As Recordset
        Set rsins = New Recordset
        rsins.Open "select slcode from FA_SLMAS where slname = '" & UCase(Trim(txtfields(2).Text)) & "' and left(slcode,2)='" & Left(Trim(txtfields(0).Text), 2) & "'", DB
        If rsins.RecordCount > 0 Then
              MsgBox "A Sub Ledger Code for this party already exists", vbCritical, head
              txtfields(0).Text = ""
              txtfields(2).SetFocus
              Exit Sub
        Else
'           abbr.Text = txtfields(1).Text
           TXname.Text = txtfields(2).Text
           vendor.Text = txtfields(0).Text
        End If
    End If
   
        BUTTON(9).SetFocus
   
End Select
End If
End If

Exit Sub
txtfields_LostFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_LostFocus of Form frmCustomer", vbInformation, head
End Sub

Public Sub QUERY_MODE()
On Error GoTo query_mode_Error
''MsgBox CVar(Me.Name)
  Opt = " "
  Set adoPrimaryRS = New Recordset
  adoPrimaryRS.Open "SELECT slcode,slname,abbr,add1,add2,add3,city,pin,state,Country,Phone1,Phone2,email,telegram,webaddr,fax,crlimit,bankadd1,bankadd2,carcode,areacode,pay_terms,crddays,tngst,tngstdt,cgstdt,cgst,ecc,pan,trn_debt,contper,Contdesg,Contphone,prtytyp,BRCODE,tax_code,insper,DISC_PER,CDISC_PER,passwd,stcode,PAYMODE,PARTY_TYPE,RANGE,DIVISION,AGENT_CODE,CARRIER_CODE,RC_NO,COLLECTORATE,TINNO,TINDT,State_Code,gststatecode,GSTINNO,email2  FROM FA_sLMAS where 1=2 " & custstr, DB, adOpenDynamic, adLockOptimistic
  Call bindcontls
  SSTab1.Tab = 0
  If adoPrimaryRS.BOF Then
    MsgBox "No Records Found", vbInformation, head
  End If
  DATLAB.Caption = pdate
  Call NEWFORM(BUTTON, GSNO)
  BUTTON(10).Enabled = False
  stbar.Panels(2).Text = "Total Records " & adoPrimaryRS.RecordCount
  Frame4.Enabled = False
  Frame7.Enabled = False
  desc.Caption = "Query"
Exit Sub
er1:
   If err = 3021 Then
    MsgBox "No records exist", vbInformation, head
   End If
   If err = -2147467259 Then
    MsgBox "Connection  could  not  be  established " & Chr(13) & " Log out and  try  after some  time ", vbInformation, head + "Connection Message"
    Screen.MousePointer = 0
   End If

Exit Sub
query_mode_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure query_mode of Form frmCustomer", vbInformation, head
End Sub
 
Private Sub txtFields_Validate(Index As Integer, Cancel As Boolean)
    On Error Resume Next
    
    
        If Opt = "add" Or Opt = "mod" Then
             If Index = 5 Then
                 If Trim(txtfields(5).Text) <> " " Then
                     Set rs1 = New Recordset
                     rs1.Open "select a.area_code,a.name,a.state_code,a.country_code from ig_area a  where a.area_code = '" & Trim(txtfields(5).Text) & "' ", DB, adOpenStatic
                    
                    If rs1.RecordCount > 0 Then
                        txtfields(5).Text = rs1("area_code")
                        txtfields(37).Text = rs1("state_code")
                        txtfields(7).Text = rs1(3)
                        txtfields(30).Text = rs1(1)
                        txtfields(8).SetFocus
                        Exit Sub
                    Else
                        Call LOOKUPAREA
                        stbar.Panels(2).Text = "Please Select a area code from the List else press cancel button"
                    End If
                    
                  End If
                End If
        End If
            
        If Opt = "add" Or Opt = "mod" Then
            If Index = 69 Then
                If Len(txtfields(69).Text) = "15" Then
                    Set rspn = New Recordset
                    rspn.Open "select  GSTINNO from fa_slmas where GSTINNO = '" & Trim(txtfields(69).Text) & "' and slcode <> '" & txtfields(0).Text & "'", DB, adOpenStatic
                
                    If rspn.RecordCount > 0 Then
                        MsgBox "This GST Number already exist " & rspn(0), vbInformation, head
                        txtfields(69) = txtfields(70)
                        txtfields(69).SetFocus
                        Exit Sub
                    Else
'                        Call LOOKUPAREA
'                        stbar.Panels(2).Text = "Please Select a area code from the List else press cancel button"
                    End If
                End If
            End If
        End If
        
    If FLG = "n" Then
        If Opt = "add" Or Opt = "mod" Then
            If Index = 5 Then
                If Trim(txtfields(5).Text) <> " " Then
                    Set rs1 = New Recordset
                    rs1.Open "select a.area_code,a.name,a.state_code,a.country_code from ig_area a  where a.area_code = '" & Trim(txtfields(5).Text) & "' ", DB, adOpenStatic
                    If rs1.RecordCount > 0 Then
                        txtfields(5).Text = rs1("area_code")
                        txtfields(37).Text = rs1("state_code")
                        txtfields(7).Text = rs1(3)
                        txtfields(30).Text = rs1(1)
                        txtfields(8).SetFocus
                        Exit Sub
                    Else
                        Call LOOKUPAREA
                        stbar.Panels(2).Text = "Please Select a area code from the List else press cancel button"
                    End If
                End If
            End If
            If Index = 23 Then
                If Trim(txtfields(23).Text) <> "" Then
                    Set rs1 = New Recordset
                    rs1.Open "select slcode,slname from fa_slmas where slcode= '" & Trim(txtfields(23).Text) & "'", DB, adOpenStatic
                    If rs1.RecordCount > 0 Then
                        txtfields(23).Text = rs1("slcode")
                        dbname.Text = rs1("slname")
                        txtfields(29).SetFocus
                        Exit Sub
                    Else
                        LookUp.clear = True
                        LookUp.query = "select slcode""Code"",slname""Description"" from fa_slmas where 1=2 " & brokerstr
                        LookUp.DefCol = "Description"
                        LookUp.Caption = "Agent Lisitng"
                        LookUp.ALIGN = "2000,5000"
                        LookUp.Show vbModal
                        If LookUp.Cancel = False Then
                            txtfields(23).Text = LookUp.Fields(0)
                            dbname.Text = LookUp.Fields(1)
                            LookUp.clear = True
                            txtfields(29).SetFocus
                        Else
                            txtfields(23).Text = ""
                            dbname.Text = ""
                            txtfields(29).SetFocus
                        End If
                        Exit Sub
                    End If
                End If
            End If
                
            If Index = 29 Then
                If Trim(txtfields(29).Text) <> "" Then
                    Set rs1 = New Recordset
                    rs1.Open "select slcode,slname from fa_slmas where slcode= '" & Trim(txtfields(29).Text) & "'", DB, adOpenStatic
                    If rs1.RecordCount > 0 Then
                        txtfields(29).Text = rs1("slcode")
                        txtfields(24).Text = rs1("slname")
                        txtfields(14).SetFocus
                        Exit Sub
                    Else
                        LookUp.clear = True
                        LookUp.query = "select slcode""Code"",slname""Description"" from fa_slmas where 1=2 " & Agentstr
                        LookUp.DefCol = "Description"
                        LookUp.Caption = "Agent Lisitng"
                        LookUp.ALIGN = "2000,5000"
                        LookUp.Show vbModal
                        If LookUp.Cancel = False Then
                            txtfields(29).Text = LookUp.Fields(0)
                            txtfields(24).Text = LookUp.Fields(1)
                            LookUp.clear = True
                            txtfields(14).SetFocus
                        Else
                            txtfields(29).Text = ""
                            txtfields(24).Text = ""
                            txtfields(14).SetFocus
                        End If
                        Exit Sub
                    End If
                End If
            End If
                        
            If Index = 25 Then
                If Trim(txtfields(25).Text) <> "" Then
                    Set rs1 = New Recordset
                    rs1.Open "select carrier_code,name from ig_carrier where carrier_code = '" & Trim(txtfields(25).Text) & "'", DB, adOpenStatic
                    If rs1.RecordCount > 0 Then
                        txtfields(25).Text = rs1("carrier_code")
                        carrier.Text = rs1("name")
                        txtfields(16).SetFocus
                        Exit Sub
                    Else
                        listlb.Caption = "CARRIER LISTING"
                        stbar.Panels(2).Text = "Please Select a carriercode else press Cancel Button "
                        Ksldesc1.conn = connectstring
                        Ksldesc1.table = "IG_CARRIER WHERE CARRIER_CODE IS NOT NULL"
                        
                        Ksldesc1.listfield1 = "CARRIER_CODE"
                        Ksldesc1.listfield2 = "NAME"
                        Frame3.Visible = True
                        Frame3.ZOrder
                        Ksldesc1.SetFocus
                    End If
                End If
            End If
            
            
            
        End If
            If Opt = "add" Then
            If Index = 2 Then
                If txtfields(2).Text = "" Then
                    MsgBox "Please Enter Name", vbInformation, head
                    Cancel = True
                    Exit Sub
                End If
                If (txtfields(0).Text = "" And Not txtfields(2).Text = "") Or txtfields(0).Text <> "" Then
                    Set Rs = New Recordset
                    s = Mid$(Trim(txtfields(2).Text), 1, 1)
                    s = prty & s
                    If CustLen = 7 Then
                        Rs.Open "select max(CAST(substring(slcode,4,7) AS NUMERIC)) from FA_SLMAS where slcode like '" & s & "%' ", DB, adOpenStatic, adLockBatchOptimistic
                        If Not (Rs.BOF Or IsNull(Rs(0))) Then
                            If Val(Rs(0)) < 9 Then
                                txtfields(0).Text = s & "000" & Val(Rs(0)) + 1
                            ElseIf Val(Rs(0)) < 99 Then
                                txtfields(0).Text = s & "00" & Val(Rs(0)) + 1
                            ElseIf Val(Rs(0)) < 999 Then
                                txtfields(0).Text = s & "0" & Val(Rs(0)) + 1
                            Else
                                txtfields(0).Text = s & Val(Rs(0)) + 1
                            End If
                        Else
                            txtfields(0).Text = s & "0001"
                            txtfields(3).SetFocus
                        End If
                    ElseIf CustLen = 6 Then
                        Rs.Open "select max(CAST(substring(slcode,4,6) AS NUMERIC)) from FA_SLMAS where slcode like '" & s & "%' ", DB, adOpenStatic, adLockBatchOptimistic
                        If Not (Rs.BOF Or IsNull(Rs(0))) Then
                            If Val(Rs(0)) < 9 Then
                                txtfields(0).Text = s & "00" & Val(Rs(0)) + 1
                            ElseIf Val(Rs(0)) < 99 Then
                                txtfields(0).Text = s & "0" & Val(Rs(0)) + 1
                            Else
                                txtfields(0).Text = s & Val(Rs(0)) + 1
                            End If
                        Else
                            txtfields(0).Text = s & "001"
                        End If
                    End If
                    

                    Dim rsins As Recordset
                    Set rsins = New Recordset
                    rsins.Open "select slcode from FA_SLMAS where slname = '" & UCase(Trim(txtfields(2).Text)) & "'  and left(slcode,2)='" & Left(Trim(txtfields(0).Text), 2) & "'", DB
                    If rsins.RecordCount > 0 Then
                          MsgBox "A Sub Ledger Code for this party already exists", vbCritical, head
                          txtfields(0).Text = ""
                          txtfields(2).Text = ""
                          Cancel = True
                          txtfields(2).SetFocus
                          Exit Sub
                    Else
                       TXname.Text = txtfields(2).Text
                       vendor.Text = txtfields(0).Text
                       txtfields(1).SetFocus
                       'Exit Sub
                    End If
                End If
            End If
        End If
    End If
End Sub
Public Sub header(pg As Integer, c As Integer)
            Dim Str As String
On Error GoTo header_Error

            Print #a,
            Print #a, Space(5) & Chr(27) & "E" & CENTRE(divname, 62, " ") & Chr(27) & "F"
            Print #a, Space(62)
            Str = CStr(Format(pdate, "DD/MM/YYYY")) + Space(2)
            Print #a, Space(5) + "CUSTOMER LISTING" + Space(29) + "Dt: " & Str + "Pg.:" + Padl(CStr(pg), 3, " ")
            Print #a, Space(5) + String(68, "-")
            Print #a, Space(5) + "CustomerCode Name                                     "
            Print #a, Space(5) + String(68, "-")

Exit Sub
header_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure header of Form frmCustomer", vbInformation, head

End Sub

Sub LOOKUPADD()
On Error GoTo LOOKUPADD_Error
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
        custstr1 = custstr1 + " or prtytyp like '" & st & "%'"
    End If
    
    I = 0
    Do While I <> p And p <> 1
        custstr1 = custstr1 + " or  prtytyp like '" & ST1(I) & "%'"
        I = I + 1
    Loop

    LookUp.clear = True
    LookUp.query = "SELECT PRTYTYP""PartyType"",PRTYHEAD""PartyHead"" FROM FA_PRTY WHERE 1=2 " & custstr1
    LookUp.DefCol = "PartyHead"
    LookUp.ALIGN = "1500,3500"
    LookUp.Caption = "Party Type Listing"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
           FLG = "n"
           prty = LookUp.Fields(0)
           LookUp.clear = True
            Buttonframe.Enabled = True
           txtfields(2).SetFocus
    Else
           Buttonframe.Enabled = True
           Opt = " "
           Call cancl(BUTTON, 10)
           BUTTON(0).SetFocus
           Call QUERY_MODE
    End If

Exit Sub
LOOKUPADD_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure LOOKUPADD of Form frmCustomer", vbInformation, head
End Sub

Sub LOOKUPCUST_TYPE()
   
On Error GoTo LOOKUPCUST_TYPE_Error

    LookUp.clear = True
    LookUp.query = "SELECT CUST_TYPE""CustomerType"",Description FROM IG_CUSTTYPE "
    LookUp.DefCol = "DESCRIPTION"
    LookUp.ALIGN = "1500,3500"
    LookUp.Caption = "Customer Type Listing"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
           FLG = "n"
           prtyTXT.Text = LookUp.Fields(0)
           txtfields(35).Text = LookUp.Fields(1)
           LookUp.clear = True
           Buttonframe.Enabled = True
           txtfields(3).SetFocus
    Else
           Buttonframe.Enabled = True
           LookUp.clear = True
           prtyTXT.Text = ""
           txtfields(35).Text = ""
           txtfields(3).SetFocus
    End If

Exit Sub
LOOKUPCUST_TYPE_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure LOOKUPCUST_TYPE of Form frmCustomer", vbInformation, head
End Sub
Sub CityLookup()
On Error GoTo StateLookup_Error
CITY:
 'If Trim(txtFields(5).Text) = "" Then
    LookUp.clear = True
    LookUp.query = "SELECT Area_code ""City Code"", a.NAME""City Name"",B.STATE_CODE as ""State Code"",B.NAME AS State,C.NAME AS Country ,isnull(gststatecode,'0') [GST State Code] FROM IG_AREA a, IG_STATE B,ig_countRY C WHERE A.STATE_CODE=B.STATE_CODE AND A.COUNTRY_CODE=C.COUNTRY_CODE"
    LookUp.Caption = "State Listing"
    LookUp.DefCol = "Area Name"
    LookUp.ALIGN = "1500,2000,0,2000,2000"
    
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
        txtfields(5).Text = LookUp.Fields(1)
        txtfields(35).Text = LookUp.Fields(2)
        txtfields(6).Text = LookUp.Fields(3)
        txtfields(7).Text = LookUp.Fields(4)
        txtfields(70).Text = LookUp.Fields("GST State Code")
        txtfields(69).Text = Trim(CStr(LookUp.Fields("GST State Code")) + "" + CStr(Trim(txtfields(19).Text)))
        
'        txtFields(5).Locked = True
        txtfields(35).Locked = True
        txtfields(6).Locked = True
        txtfields(7).Locked = True
           txtfields(8).SetFocus
        LookUp.clear = True
    Else
        txtfields(5).Text = ""
        txtfields(35).Text = ""
        txtfields(6).Text = ""
        txtfields(7).Text = ""
        txtfields(5).SetFocus
        
    End If
'End If

Exit Sub
StateLookup_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure StateLookup of Form slmaster", vbInformation, head
End Sub



Sub LOOKUPAREA()
   
On Error GoTo LOOKUPAREA_Error
    
    LookUp.clear = True
    LookUp.query = "SELECT AREA_CODE""AreaCode"",Name FROM IG_AREA "
    LookUp.DefCol = "NAME"
    LookUp.ALIGN = "1500,3500"
    LookUp.Caption = "Area Code Listing"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
           FLG = "n"
           txtfields(5).Text = LookUp.Fields(0)
           txtfields(30).Text = LookUp.Fields(1)
           Set Rs = New Recordset
           Rs.Open "select state_code,country_code from ig_area where area_code='" & LookUp.Fields(0) & "' ", DB, adOpenStatic
           If Rs.RecordCount = 0 Then
            txtfields(37).Text = Rs("state_code")
            txtfields(7).Text = Rs("country_code")
           End If
           
            Set Rs = New Recordset
           Rs.Open "select state_code,country_code from ig_area where area_code='" & LookUp.Fields(0) & "' ", DB, adOpenStatic
           If Rs.RecordCount = 0 Then
            txtfields(37).Text = Rs("state_code")
            txtfields(7).Text = Rs("country_code")
           End If
           
           Set Rs = New Recordset
           Rs.Open "SELECT Area_code ""City Code"", a.NAME""City Name"",B.STATE_CODE as ""State Code"",B.NAME AS State,C.NAME AS Country ,isnull(gststatecode,'0') GSTStateCode FROM IG_AREA a, IG_STATE B,ig_countRY C WHERE A.STATE_CODE=B.STATE_CODE AND A.COUNTRY_CODE=C.COUNTRY_CODE AND B.STATE_CODE='" & Trim(txtfields(37).Text) & "' ", DB
           If Not Rs.EOF Then
                If Trim(Rs("GSTStateCode")) = "0" Then
                MsgBox " STATE CODE NOT MAPPED IN STATE SETUP ", vbInformation, head
                Call BUTTON_Click(10)
                Exit Sub
                End If
                If Left(Combo1.Text, 1) = "R" Then
                    txtfields(69).Text = Trim(Rs("GSTStateCode"))
                Else
                    txtfields(69).Text = ""
                    txtfields(69).Locked = True
                    txtfields(9).SetFocus
                End If
                
                txtfields(70).Text = Trim(Rs("GSTStateCode"))
           Else
                MsgBox " STATE CODE NOT MAPPED IN STATE SETUP ", vbInformation, head
                Call BUTTON_Click(10)
                Exit Sub
         
           End If
           
           LookUp.clear = True
           Buttonframe.Enabled = True
           txtfields(5).SetFocus
           
    Else
           Buttonframe.Enabled = True
           LookUp.clear = True
           txtfields(5).Text = ""
           txtfields(30).Text = ""
           txtfields(5).SetFocus
    End If

Exit Sub
LOOKUPAREA_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure LOOKUPAREA of Form frmCustomer", vbInformation, head
End Sub

Sub LOOKUPMODIFY()

On Error GoTo LOOKUPMODIFY_Error

    LookUp.clear = True
    LookUp.query = "SELECT slcode""Code"",slname""Description"" FROM fa_slmas WHERE 1=2 " & custstr
    LookUp.DefCol = "Description"
    LookUp.ALIGN = "1500,3500"
    LookUp.Caption = "Customer Listing"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
            Set Rs = New Recordset
            Rs.Open "Select COUNT(*) from fa_cstrn A,IG_RCONTHD B,IG_RBOHD C where  TRNTYPE = 'SA' AND B.DIVCODE =A.DIVCODE AND C.DIVCODE=A.DIVCODE AND A.DIVCODE = '" & Divcode & "' and (A.slcode = '" & LookUp.Fields(0) & "' OR B.CUST_CODE = '" & LookUp.Fields(0) & "' OR C.CUST_CODE = '" & LookUp.Fields(0) & "')", DB, adOpenStatic, adLockBatchOptimistic
            If Rs.EOF = False And Rs(0) <> 0 Then
                Call ENABLCONTLS
                txtfields(2).Locked = True
            Else
                Call ENABLCONTLS
                txtfields(2).Locked = False
            End If
            Buttonframe.Enabled = True
            SSTab1.Enabled = True
            txtfields(0).Locked = True
            txtfields(1).Locked = True
            prtyTXT.Locked = True
            TXname.Locked = True
            
            SSTab1.Tab = 0
            stbar.Panels(2).Text = "Select a code from the list"
            Call adddelmod(BUTTON)
            DB.BeginTrans
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "select SLCODE,SLNAME,PARTY_TYPE,ABBR,ADD1,ADD2,ADD3,CITY,PIN,STATE,COUNTRY,PHONE1,PHONE2,EMAIL,telegram,WEBADDR,FAX,crlimit,carcode,areacode,pay_terms,crddays,TNGST,CGST,TNGSTDT,CGSTDT,ECC,PAN,contper,contdesg,contphone,prtytyp,BRCODE,paymode,range,division,agent_code,carrier_code,rc_no,collectorate,TINNO,TINDT,state_code,gststatecode,GSTINNO,supptype,email2  from fa_slmas where slcode='" & Trim(LookUp.Fields(0)) & "'", DB, adOpenDynamic, adLockBatchOptimistic
            Call bindcontls
            stbar.Panels(2).Text = "Modification"
            txtfields(3).SetFocus
             
    Else
            Call BUTTON_Click(10)
    End If

Exit Sub
LOOKUPMODIFY_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure LOOKUPMODIFY of Form frmCustomer", vbInformation, head
End Sub

Sub LOOKUPDELETE()
On Error GoTo LOOKUPDELETE_Error

    LookUp.clear = True
    LookUp.query = "SELECT slcode""Code"",slname""Description"" FROM fa_slmas WHERE 1=2 " & custstr
    LookUp.DefCol = "Description"
    LookUp.ALIGN = "1500,3500"
    LookUp.Caption = "Customer Listing"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
            Buttonframe.Enabled = True
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "select SLCODE,SLNAME,PARTY_TYPE,ABBR,ADD1,ADD2,ADD3,CITY,PIN,STATE,COUNTRY,PHONE1,PHONE2,EMAIL,telegram,WEBADDR,FAX,crlimit,carcode,areacode,pay_terms,crddays,TNGST,CGST,TNGSTDT,CGSTDT,ECC,PAN,contper,contdesg,contphone,prtytyp,BRCODE,paymode,range,division,agent_code,carrier_code,rc_no,collectorate ,gststatecode,GSTINNO,email2  from fa_slmas where slcode='" & Trim(LookUp.Fields(0)) & "'", DB, adOpenDynamic, adLockBatchOptimistic
            Call bindcontls
            Call ENABLCONTLS
            txtfields(0).Locked = True
            txtfields(1).Locked = True
            txtfields(2).Locked = True
            prtyTXT.Locked = True
            DB.BeginTrans
            SSTab1.Tab = 0
            'calling addmoddel procedure from module
            Call adddelmod(BUTTON)
            'stbar.Panels(2).Text = "Select a code from the list"
            stbar.Panels(2).Text = "Choose SAVE or CANCEL Button"
    Else
            Call BUTTON_Click(10)
    End If

Exit Sub
LOOKUPDELETE_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure LOOKUPDELETE of Form frmCustomer", vbInformation, head
End Sub

Sub LOOKUPFIND()
On Error GoTo LOOKUPFIND_Error

    LookUp.clear = True
    LookUp.query = "SELECT slcode""Code"",slname""Description"" FROM fa_slmas WHERE 1=2 " & custstr
    LookUp.DefCol = "Description"
    LookUp.ALIGN = "1500,3500"
    LookUp.Caption = "Customer Listing"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
            'Screen.MousePointer = 11
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "select SLCODE,SLNAME,PARTY_TYPE,ABBR,ADD1,ADD2,ADD3,CITY,PIN,STATE,COUNTRY,PHONE1,PHONE2,EMAIL,telegram,WEBADDR,FAX,crlimit,carcode,areacode,pay_terms,crddays,TNGST,CGST,TNGSTDT,CGSTDT,ECC,PAN,contper,contdesg,contphone,prtytyp,BRCODE,paymode,range,division,agent_code,carrier_code,rc_no,collectorate,gststatecode,GSTINNO,email2  from fa_slmas where slcode='" & Trim(LookUp.Fields(0)) & "'", DB, adOpenDynamic, adLockBatchOptimistic
            Call bindcontls
            'Screen.MousePointer = 0
            'Frame6.Visible = False
            Buttonframe.Enabled = True
            SSTab1.Visible = True
            BUTTON(0).Enabled = False
            BUTTON(1).Enabled = False
            BUTTON(2).Enabled = False
            BUTTON(3).Enabled = False
            BUTTON(4).Enabled = False
            BUTTON(5).Enabled = False
            BUTTON(6).Enabled = False
            BUTTON(7).Enabled = False
            BUTTON(8).Enabled = False
            BUTTON(9).Enabled = False
            BUTTON(10).Enabled = True
            LookUp.clear = True
            BUTTON(10).SetFocus
    Else
            Screen.MousePointer = 11
            Buttonframe.Enabled = True
         ''   Frame6.Visible = False
            SSTab1.Visible = True
            Call QUERY_MODE
            BUTTON(0).Enabled = True
            BUTTON(0).SetFocus
            Screen.MousePointer = 0
    End If

Exit Sub
LOOKUPFIND_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure LOOKUPFIND of Form frmCustomer", vbInformation, head
End Sub
Private Sub excelrecdate()

        Set XLSheet = Myxl.ActiveSheet
        
        Myxl.Caption = "Customer List"
   
        Set RSnew = New Recordset
        RSnew.Open "SELECT div_printname,DIV_UNITNAME FROM PP_DIVMAS WHERE DIVCODE='" & Divcode & "'", DB

        XLSheet.Cells(1, 1).value = ""
        XLSheet.Range("A1", "W1").MergeCells = True
        With XLSheet.Range("A1").Font
        .Bold = True
        .Size = 12
        .Color = vbBlue
        End With
        

        XLSheet.Cells(2, 5).value = "Customer List"

        XLSheet.Range("A2", "W2").MergeCells = True
        With XLSheet.Range("A2", "W2").Font
        .Bold = True
        .Size = 12
        .Color = vbBlue
        End With


Set rs1 = New Recordset


    On Error Resume Next
               

        Set Rs = New Recordset
                
        Rs.Open "exec  KSP_EXCELCUSTMSTSSALES ", DB, adOpenKeyset, adLockReadOnly
        
        If Not Rs.EOF Then
          co = 3

                XLSheet.Cells(co, 1).value = " S.No. "
                XLSheet.Cells(co, 2).value = " Customer Code "
                XLSheet.Cells(co, 3).value = " Customer Name "
                XLSheet.Cells(co, 4).value = " Address1 "
                XLSheet.Cells(co, 5).value = " Address2 "
                XLSheet.Cells(co, 6).value = " Address3 "
                XLSheet.Cells(co, 7).value = " City "
                XLSheet.Cells(co, 8).value = " Pin "
                XLSheet.Cells(co, 9).value = " State "
                XLSheet.Cells(co, 10).value = " Country "
                XLSheet.Cells(co, 11).value = " GSTIN "
                XLSheet.Cells(co, 12).value = " State code "
                XLSheet.Cells(co, 13).value = " PAN No. "
                XLSheet.Cells(co, 14).value = " UAM No. "
                XLSheet.Cells(co, 15).value = " Phone No. "
                XLSheet.Cells(co, 16).value = " Email "
                XLSheet.Cells(co, 17).value = " Contact Person "
                XLSheet.Cells(co, 18).value = " Designation "
                XLSheet.Cells(co, 19).value = " MSME Registration "
                XLSheet.Cells(co, 20).value = " Type of Enterprises "
                XLSheet.Cells(co, 21).value = " Group "
                XLSheet.Cells(co, 22).value = " Credit Days "
                XLSheet.Cells(co, 23).value = " Payment terms "
                
                m_ROW = XLSheet.UsedRange.Rows.count
                lr = "A" & m_ROW
                HR = "W" & m_ROW

                With XLSheet.Range(lr, HR).Font
                .Bold = True
                .Size = 9
                .Color = vbBlue
                End With
                XLSheet.Range(lr, HR).Columns.AutoFit
                XLSheet.Range(lr, HR).Rows.AutoFit
                m = XLSheet.UsedRange.Rows.count
                Max = m + 1
                I = 0
                Do While Not Rs.EOF
                'intervalminutes = 0
            m_ROW = XLSheet.UsedRange.Rows.count
            
            XLSheet.Cells(Max, 1) = Rs.Fields("SNO")
            XLSheet.Cells(Max, 2) = Rs.Fields("slcode")
            XLSheet.Cells(Max, 3) = Trim(Rs.Fields("slname"))
            XLSheet.Cells(Max, 4) = Rs.Fields("add1")
            XLSheet.Cells(Max, 5) = Rs.Fields("add2")
            XLSheet.Cells(Max, 6) = Rs.Fields("add3")
            XLSheet.Cells(Max, 7) = Rs.Fields("city")
            XLSheet.Cells(Max, 8) = Rs.Fields("pin")
            XLSheet.Cells(Max, 9) = Rs.Fields("state")
            XLSheet.Cells(Max, 10) = Rs.Fields("country")
            XLSheet.Cells(Max, 11) = Rs.Fields("GSTINNO")
            XLSheet.Cells(Max, 12) = Rs.Fields("state_code")
            XLSheet.Cells(Max, 13) = Rs.Fields("pan")
            XLSheet.Cells(Max, 14) = Rs.Fields("UAM")
            XLSheet.Cells(Max, 15) = Rs.Fields("phone1")
            XLSheet.Cells(Max, 16) = Rs.Fields("email")
            XLSheet.Cells(Max, 17) = Rs.Fields("contper")
            XLSheet.Cells(Max, 18) = Rs.Fields("contdesg")
            XLSheet.Cells(Max, 19) = Rs.Fields("MSME_Registration")
            XLSheet.Cells(Max, 20) = Rs.Fields("TypeofEnterprise")
            XLSheet.Cells(Max, 21) = Rs.Fields("GROUPCODE")
            XLSheet.Cells(Max, 22) = Rs.Fields("crddays")
            XLSheet.Cells(Max, 23) = Rs.Fields("pay_terms")
            
            
           m = XLSheet.UsedRange.Rows.count

                m_ROW = XLSheet.UsedRange.Rows.count
                MR = "M" & m_ROW
                Rs.MoveNext
                m_ROW = XLSheet.UsedRange.Rows.count

                m_ROW = XLSheet.UsedRange.Rows.count
                m = XLSheet.UsedRange.Rows.count
              
                lr = "A" & m_ROW
                HR = "W" & m_ROW
                With XLSheet.Range(lr, HR).Font
                .Bold = False
                .Size = 9
                .Color = vbBlack
                End With
                XLSheet.Columns.AutoFit
                XLSheet.Rows.AutoFit
                
                
                Max = Max + 1
                I = I + 1
               Loop
                   
                
                XLSheet.Columns.AutoFit
                XLSheet.Rows.AutoFit

                m_ROW = XLSheet.UsedRange.Rows.count
                MR = "M" & m_ROW
                m = XLSheet.UsedRange.Rows.count
                Max = m + 1
                   
                 lr = "A" & m_ROW
                 HR = "W" & m_ROW
                 
               
                XLSheet.Columns.AutoFit
                XLSheet.Rows.AutoFit

                m_ROW = XLSheet.UsedRange.Rows.count
                
                lr = "A" & 1
                HR = "W" & m_ROW
                
              
                With XLSheet.Range(lr, HR)
                .Borders.LineStyle = xlThin
                .Font.Size = 9
                With .Borders(xlInsideHorizontal)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
                End With

                With .Borders(xlInsideVertical)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
                End With

                With .Borders(xlEdgeTop)
                .Weight = xlThin
                End With

                With .Borders(xlEdgeBottom)
                .Weight = xlThin
                End With
                End With

                Myxl.Application.Visible = True
            Set RSnew = New Recordset
        RSnew.Open "SELECT div_printname,DIV_UNITNAME FROM PP_DIVMAS WHERE DIVCODE='" & Divcode & "'", DB
        XLSheet.Cells(1, 1).value = "                                                                                                                                                                                  " & RSnew(0) & "   "
        XLSheet.Range("A1", "W1").HorizontalAlignment = Excel.xlCenter
        XLSheet.Range("A1", "W1").MergeCells = True
        With XLSheet.Range("A1", "W1").Font
        .Bold = True
        .Size = 14
        .Color = vbBlue
        .HorizontalAlignment = Excel.xlCenter
        End With

                Rs.Close
                Set XLSheet = Nothing
                Set Myxl = Nothing

    Else
               MsgBox "NO RECORDS FOUND", vbOKOnly, "ERROR"
                 Exit Sub
    End If
    End Sub





