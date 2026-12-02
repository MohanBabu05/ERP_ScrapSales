VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Object = "{CFC4C9B4-8AE8-11D3-A1A8-008048DB5FA9}#1.1#0"; "listacx.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form ScrapInvoice 
   Caption         =   "Scrap Invoice"
   ClientHeight    =   6870
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9240
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6870
   ScaleWidth      =   9240
   WindowState     =   2  'Maximized
   Begin TabDlg.SSTab SSTab2 
      Height          =   2910
      Left            =   210
      TabIndex        =   43
      Top             =   6660
      Width           =   16035
      _ExtentX        =   28284
      _ExtentY        =   5133
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   " "
      TabPicture(0)   =   "ScrapInvoice.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "GRDDATAGRID"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin MSDataGridLib.DataGrid GRDDATAGRID 
         Height          =   2685
         Left            =   120
         TabIndex        =   38
         Top             =   120
         Width           =   15795
         _ExtentX        =   27861
         _ExtentY        =   4736
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         HeadLines       =   2
         RowHeight       =   19
         TabAction       =   2
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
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
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Push to E-Invoice"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   12960
      Style           =   1  'Graphical
      TabIndex        =   156
      Top             =   600
      Width           =   1815
   End
   Begin VB.Frame Frame8 
      Height          =   1350
      Left            =   12120
      TabIndex        =   138
      Top             =   4920
      Visible         =   0   'False
      Width           =   5295
      Begin VB.OptionButton Option1 
         Caption         =   "Deletion"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   660
         TabIndex        =   142
         Top             =   550
         Width           =   1695
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Cancellation"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3090
         TabIndex        =   141
         Top             =   550
         Width           =   1695
      End
      Begin VB.CommandButton cmdCanDelOk 
         Caption         =   "&Ok"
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
         Left            =   1365
         TabIndex        =   140
         Top             =   885
         Width           =   900
      End
      Begin VB.CommandButton cmdCanDelCancel 
         Caption         =   "&Cancel"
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
         Left            =   2625
         TabIndex        =   139
         Top             =   870
         Width           =   900
      End
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         Caption         =   "Invoice"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   0
         TabIndex        =   143
         Top             =   90
         Width           =   5295
      End
   End
   Begin MSWinsockLib.Winsock Winsock1 
      Left            =   15600
      Top             =   840
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   16560
      Top             =   3000
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   42
      Top             =   6570
      Width           =   9240
      _ExtentX        =   16298
      _ExtentY        =   529
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   1923
            MinWidth        =   1923
            Text            =   "Kalsofte"
            TextSave        =   "Kalsofte"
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
            TextSave        =   "01/10/2026"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "05:56 PM"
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
   Begin TabDlg.SSTab SSTab3 
      Height          =   5595
      Left            =   9000
      TabIndex        =   50
      Top             =   975
      Width           =   3315
      _ExtentX        =   5847
      _ExtentY        =   9869
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   " "
      TabPicture(0)   =   "ScrapInvoice.frx":001C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame5"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame Frame5 
         Enabled         =   0   'False
         Height          =   5490
         Left            =   60
         TabIndex        =   51
         Top             =   45
         Width           =   3135
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "TaxableValue"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   33
            Left            =   1200
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   161
            Text            =   " "
            Top             =   4320
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "pack_chrg"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   32
            Left            =   1200
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   160
            Text            =   " "
            Top             =   1320
            Width           =   1815
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "TCS_AMT"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   19
            Left            =   1200
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   103
            Text            =   " "
            Top             =   2490
            Width           =   1815
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            DataField       =   "EDUCESS_TCSAMT"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   18
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   102
            Text            =   " "
            Top             =   8715
            Width           =   1455
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            DataField       =   "HSCESS_TCSAMT"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   17
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   101
            Text            =   " "
            Top             =   9045
            Width           =   1455
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            DataField       =   "ITAMT"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   3
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   99
            Text            =   " "
            Top             =   6990
            Width           =   1455
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "cess_amt"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   2
            Left            =   1200
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   97
            Text            =   " "
            Top             =   720
            Width           =   1815
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            DataField       =   "HS_CESSAMT"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000002&
            Height          =   285
            Index           =   11
            Left            =   1080
            TabIndex        =   93
            Top             =   8025
            Width           =   1455
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "roundoff"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   10
            Left            =   1200
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   91
            Text            =   " "
            Top             =   3720
            Width           =   1815
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            DataField       =   "ITSCAMT"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   4
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   86
            Text            =   " "
            Top             =   7335
            Width           =   1455
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            DataField       =   "edu_cessamt"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   0
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   84
            Text            =   " "
            Top             =   7680
            Width           =   1455
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "TAX"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   44
            Left            =   1200
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   57
            Text            =   " "
            Top             =   1920
            Width           =   1815
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "MATL_VALUE"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   40
            Left            =   1200
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   56
            Text            =   " "
            Top             =   200
            Width           =   1815
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            DataField       =   "BED_AMT"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   43
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   55
            Text            =   " "
            Top             =   6690
            Width           =   1455
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            DataField       =   "sc_amt"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   45
            Left            =   1080
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   54
            Text            =   " "
            Top             =   8400
            Width           =   1455
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFF80&
            DataField       =   "totalamt"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   360
            Index           =   47
            Left            =   1200
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   53
            Text            =   " "
            Top             =   4950
            Width           =   1815
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "others"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   46
            Left            =   1200
            Locked          =   -1  'True
            MaxLength       =   11
            TabIndex        =   52
            Text            =   " "
            Top             =   3135
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Taxable Value "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Index           =   18
            Left            =   80
            TabIndex        =   162
            Top             =   4320
            Visible         =   0   'False
            Width           =   1125
            WordWrap        =   -1  'True
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Packing Charges "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Index           =   17
            Left            =   80
            TabIndex        =   159
            Top             =   1200
            Width           =   1485
            WordWrap        =   -1  'True
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Cess"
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
            Index           =   3
            Left            =   80
            TabIndex        =   98
            Top             =   765
            Width           =   465
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Assessable Value"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Index           =   2
            Left            =   80
            TabIndex        =   62
            Top             =   180
            Width           =   1125
            WordWrap        =   -1  'True
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Others"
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
            Index           =   15
            Left            =   80
            TabIndex        =   106
            Top             =   3195
            Width           =   585
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "EC ON TCS"
            Height          =   195
            Index           =   14
            Left            =   120
            TabIndex        =   105
            Top             =   8760
            Width           =   855
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Round off"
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
            Index           =   13
            Left            =   80
            TabIndex        =   104
            Top             =   3825
            Width           =   855
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   " IT"
            Height          =   195
            Index           =   4
            Left            =   120
            TabIndex        =   100
            Top             =   7035
            Width           =   195
         End
         Begin VB.Label Label2 
            Caption         =   "Hs Cess"
            Height          =   255
            Left            =   120
            TabIndex        =   92
            Top             =   8040
            Width           =   825
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "HS ON TCS"
            Height          =   195
            Index           =   12
            Left            =   120
            TabIndex        =   90
            Top             =   9090
            Width           =   870
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "IT SC"
            Height          =   195
            Index           =   11
            Left            =   120
            TabIndex        =   87
            Top             =   7380
            Width           =   405
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Edu Cess"
            Height          =   195
            Index           =   0
            Left            =   120
            TabIndex        =   83
            Top             =   7710
            Width           =   675
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "GST"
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
            Index           =   6
            Left            =   80
            TabIndex        =   63
            Top             =   1965
            Width           =   420
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "BED"
            Height          =   195
            Index           =   5
            Left            =   120
            TabIndex        =   61
            Top             =   6735
            Width           =   330
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Surcharge"
            Height          =   195
            Index           =   7
            Left            =   120
            TabIndex        =   60
            Top             =   8445
            Width           =   735
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Invoice Amount "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   480
            Index           =   8
            Left            =   80
            TabIndex        =   59
            Top             =   4920
            Width           =   1170
            WordWrap        =   -1  'True
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "TCS"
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
            Index           =   9
            Left            =   80
            TabIndex        =   58
            Top             =   2520
            Width           =   405
         End
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5610
      Left            =   225
      TabIndex        =   64
      Top             =   960
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   9895
      _Version        =   393216
      Tabs            =   2
      Tab             =   1
      TabsPerRow      =   2
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&Customer"
      TabPicture(0)   =   "ScrapInvoice.frx":0038
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame12"
      Tab(0).Control(1)=   "Frame1"
      Tab(0).Control(2)=   "chk_duty"
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "&Carrier"
      TabPicture(1)   =   "ScrapInvoice.frx":0054
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Frame2"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame Frame12 
         Caption         =   "GST"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   675
         Left            =   -74880
         TabIndex        =   117
         Top             =   4800
         Width           =   8505
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "cgstamt"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   110
            Left            =   720
            Locked          =   -1  'True
            TabIndex        =   120
            Text            =   " "
            Top             =   170
            Width           =   1635
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "sgstamt"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   109
            Left            =   3600
            Locked          =   -1  'True
            TabIndex        =   119
            Text            =   " "
            Top             =   165
            Width           =   1635
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            DataField       =   "igstamt"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   360
            Index           =   108
            Left            =   6240
            Locked          =   -1  'True
            TabIndex        =   118
            Text            =   " "
            Top             =   170
            Width           =   1635
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "IGST"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   61
            Left            =   5610
            TabIndex        =   123
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "SGST"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   59
            Left            =   2970
            TabIndex        =   122
            Top             =   240
            Width           =   465
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "CGST"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   58
            Left            =   150
            TabIndex        =   121
            Top             =   210
            Width           =   465
         End
      End
      Begin VB.Frame Frame2 
         Height          =   5175
         Left            =   120
         TabIndex        =   74
         Top             =   390
         Width           =   8565
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            DataField       =   "PACK_CHRG"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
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
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   74
            Left            =   1725
            TabIndex        =   157
            Top             =   3500
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Total_Quantity"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.000"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   1
            EndProperty
            Enabled         =   0   'False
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
            Height          =   330
            Index           =   27
            Left            =   5115
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   149
            TabStop         =   0   'False
            Top             =   4440
            Width           =   1400
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "TCSAssValue"
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   24
            Left            =   4410
            MaxLength       =   15
            TabIndex        =   116
            Top             =   4830
            Visible         =   0   'False
            Width           =   825
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "hscess_tcsPer"
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   23
            Left            =   3540
            MaxLength       =   15
            TabIndex        =   115
            Top             =   4830
            Visible         =   0   'False
            Width           =   825
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "Educess_tcsPer"
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   22
            Left            =   2670
            MaxLength       =   15
            TabIndex        =   114
            Top             =   4830
            Visible         =   0   'False
            Width           =   825
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "tcs_Per"
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   21
            Left            =   1800
            MaxLength       =   15
            TabIndex        =   113
            Top             =   4830
            Visible         =   0   'False
            Width           =   825
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "Remarks"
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
            Index           =   20
            Left            =   1725
            MaxLength       =   500
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   37
            Top             =   3915
            Width           =   6450
         End
         Begin VB.TextBox txtTaxCode 
            Appearance      =   0  'Flat
            DataField       =   "tax_code"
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
            Left            =   1725
            MaxLength       =   3
            TabIndex        =   36
            Top             =   3045
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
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
            Left            =   2715
            TabIndex        =   95
            TabStop         =   0   'False
            Top             =   3045
            Width           =   5220
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "VEHICLENO"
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
            Index           =   34
            Left            =   1725
            MaxLength       =   70
            MultiLine       =   -1  'True
            TabIndex        =   29
            Top             =   585
            Width           =   4900
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "CONS_ADD4"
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
            Index           =   64
            Left            =   1725
            MaxLength       =   30
            TabIndex        =   35
            Top             =   2610
            Width           =   6210
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "CONS_ADD3"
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
            Index           =   63
            Left            =   1725
            MaxLength       =   30
            TabIndex        =   34
            Top             =   2190
            Width           =   6210
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "CONS_ADD2"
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
            Index           =   62
            Left            =   1725
            MaxLength       =   30
            TabIndex        =   33
            Top             =   1770
            Width           =   6210
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "cons_add1"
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
            Index           =   61
            Left            =   1725
            MaxLength       =   30
            TabIndex        =   32
            Top             =   1365
            Width           =   6210
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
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
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   30
            Left            =   2715
            Locked          =   -1  'True
            MaxLength       =   25
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   202
            Width           =   5220
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "carr_code"
            BeginProperty DataFormat 
               Type            =   0
               Format          =   "#0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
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
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   29
            Left            =   1725
            MaxLength       =   11
            TabIndex        =   27
            Top             =   202
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "lr_number"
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
            Index           =   35
            Left            =   1725
            MaxLength       =   20
            TabIndex        =   30
            Top             =   975
            Width           =   1815
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "LRDATE"
            Height          =   280
            Index           =   3
            Left            =   4875
            TabIndex        =   31
            Top             =   1005
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   503
            _Version        =   393216
            BorderStyle     =   0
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
            Height          =   360
            Index           =   3
            Left            =   4830
            TabIndex        =   75
            Top             =   960
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   635
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   146407425
            CurrentDate     =   37211
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "LRDATE"
            Height          =   280
            Index           =   1
            Left            =   1800
            TabIndex        =   135
            Top             =   4485
            Visible         =   0   'False
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   503
            _Version        =   393216
            BorderStyle     =   0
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
            Height          =   360
            Index           =   1
            Left            =   1725
            TabIndex        =   136
            Top             =   4440
            Visible         =   0   'False
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   635
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   146407425
            CurrentDate     =   37211
         End
         Begin VB.Label Label7 
            Caption         =   "Packing and Forwarding Charges"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   120
            TabIndex        =   158
            Top             =   3480
            Width           =   1455
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Total Quantity"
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
            Index           =   6
            Left            =   3720
            TabIndex        =   150
            Top             =   4440
            Width           =   1230
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Po Date"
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
            TabIndex        =   137
            Top             =   4485
            Width           =   735
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Remarks"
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
            TabIndex        =   112
            Top             =   4080
            Width           =   825
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Tax ID"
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
            TabIndex        =   96
            Top             =   3120
            Width           =   585
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Vehicle Number"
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
            Index           =   44
            Left            =   150
            TabIndex        =   80
            Top             =   660
            Width           =   1440
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Consignee Addr."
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
            Index           =   16
            Left            =   150
            TabIndex        =   79
            Top             =   1440
            Width           =   1500
         End
         Begin VB.Label Label1 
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
            Index           =   27
            Left            =   150
            TabIndex        =   78
            Top             =   270
            Width           =   825
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "LR Number "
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
            Index           =   30
            Left            =   150
            TabIndex        =   77
            Top             =   1050
            Width           =   1065
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "LR Date"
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
            Index           =   34
            Left            =   3720
            TabIndex        =   76
            Top             =   1020
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         Height          =   4395
         Left            =   -74880
         TabIndex        =   65
         Top             =   360
         Width           =   9495
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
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
            Index           =   31
            Left            =   3000
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   155
            TabStop         =   0   'False
            Top             =   3480
            Width           =   5550
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "Del_Code"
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
            Index           =   28
            Left            =   1635
            MaxLength       =   10
            TabIndex        =   154
            Top             =   3480
            Width           =   1335
         End
         Begin VB.ComboBox Combo2 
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
            ItemData        =   "ScrapInvoice.frx":0070
            Left            =   6240
            List            =   "ScrapInvoice.frx":007A
            TabIndex        =   9
            Text            =   "N-NO"
            Top             =   720
            Width           =   1530
         End
         Begin VB.ComboBox CMBRCM 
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
            ItemData        =   "ScrapInvoice.frx":008B
            Left            =   5160
            List            =   "ScrapInvoice.frx":0095
            TabIndex        =   20
            Text            =   "N-NO"
            Top             =   3960
            Width           =   1170
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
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
            Index           =   25
            Left            =   5400
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   125
            TabStop         =   0   'False
            Top             =   1680
            Width           =   3135
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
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
            Height          =   330
            Index           =   26
            Left            =   1635
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   124
            TabStop         =   0   'False
            Top             =   1670
            Width           =   1335
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "Bags_Det"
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
            Index           =   15
            Left            =   1635
            TabIndex        =   19
            Top             =   3915
            Width           =   1770
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "CEX_INV_TYPE"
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
            Index           =   9
            Left            =   1635
            Locked          =   -1  'True
            MaxLength       =   8
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   720
            Width           =   750
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "CEX_INV_NO"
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
            Index           =   8
            Left            =   2445
            Locked          =   -1  'True
            MaxLength       =   8
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   720
            Width           =   1425
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "INV_TYPE"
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
            Index           =   5
            Left            =   1635
            MaxLength       =   8
            TabIndex        =   8
            Top             =   240
            Width           =   750
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "Despatch_to"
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
            Index           =   13
            Left            =   1635
            MaxLength       =   6
            TabIndex        =   18
            Top             =   3030
            Width           =   1335
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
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
            Index           =   14
            Left            =   3000
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   3030
            Width           =   5550
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "rem_time"
            BeginProperty DataFormat 
               Type            =   0
               Format          =   "dd/mm/yyyy hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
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
            ForeColor       =   &H00800000&
            Height          =   360
            Index           =   37
            Left            =   5640
            MaxLength       =   8
            TabIndex        =   16
            Top             =   2520
            Width           =   825
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "prep_time"
            BeginProperty DataFormat 
               Type            =   0
               Format          =   "dd/mm/yyyy hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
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
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   36
            Left            =   3960
            MaxLength       =   8
            TabIndex        =   15
            Top             =   2520
            Width           =   750
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "bank"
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
            Index           =   12
            Left            =   5400
            MaxLength       =   20
            TabIndex        =   12
            Top             =   2100
            Width           =   3135
         End
         Begin VB.ComboBox Combo1 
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
            ItemData        =   "ScrapInvoice.frx":00A6
            Left            =   1635
            List            =   "ScrapInvoice.frx":00B3
            Style           =   2  'Dropdown List
            TabIndex        =   11
            Top             =   2070
            Width           =   1470
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "PARTY_NAME"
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
            Index           =   7
            Left            =   3000
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   1200
            Width           =   5550
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "PARTY_CODE"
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
            Index           =   6
            Left            =   1635
            MaxLength       =   7
            TabIndex        =   10
            Top             =   1200
            Width           =   1335
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "INVONO"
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
            Index           =   1
            Left            =   2445
            MaxLength       =   8
            TabIndex        =   21
            Top             =   240
            Width           =   1425
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "credit_day"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0;(0)"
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
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   65
            Left            =   7680
            MaxLength       =   3
            TabIndex        =   17
            Top             =   2520
            Width           =   850
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "INVDT"
            Height          =   285
            Index           =   0
            Left            =   6285
            TabIndex        =   22
            Top             =   270
            Width           =   1170
            _ExtentX        =   2064
            _ExtentY        =   503
            _Version        =   393216
            BorderStyle     =   0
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
            Height          =   360
            Index           =   0
            Left            =   6240
            TabIndex        =   66
            Top             =   225
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   635
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   146407425
            CurrentDate     =   37211
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "DEL_DATE"
            Height          =   270
            Index           =   2
            Left            =   1700
            TabIndex        =   13
            Top             =   2550
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   476
            _Version        =   393216
            BorderStyle     =   0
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
            Height          =   360
            Index           =   2
            Left            =   1635
            TabIndex        =   14
            Top             =   2520
            Width           =   1470
            _ExtentX        =   2593
            _ExtentY        =   635
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   146407425
            CurrentDate     =   37211
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   20
            Left            =   5400
            TabIndex        =   172
            Top             =   2640
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   19
            Left            =   3840
            TabIndex        =   171
            Top             =   2640
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   18
            Left            =   5160
            TabIndex        =   170
            Top             =   1680
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   17
            Left            =   1440
            TabIndex        =   169
            Top             =   2520
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   16
            Left            =   1080
            TabIndex        =   168
            Top             =   2160
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   15
            Left            =   1280
            TabIndex        =   167
            Top             =   1680
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   14
            Left            =   1200
            TabIndex        =   166
            Top             =   1280
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   13
            Left            =   5040
            TabIndex        =   165
            Top             =   360
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   12
            Left            =   480
            TabIndex        =   164
            Top             =   960
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   11
            Left            =   1200
            TabIndex        =   163
            Top             =   300
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Delivery Id "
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
            Index           =   8
            Left            =   150
            TabIndex        =   153
            Top             =   3540
            Width           =   1005
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Is Service Invoice"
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
            Index           =   7
            Left            =   4425
            TabIndex        =   152
            Top             =   720
            Width           =   1575
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "RCM"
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
            Index           =   57
            Left            =   4560
            TabIndex        =   128
            Top             =   4005
            Width           =   450
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "State Code"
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
            Index           =   3
            Left            =   150
            TabIndex        =   127
            Top             =   1680
            Width           =   1005
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "GSTIN"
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
            Index           =   5
            Left            =   4425
            TabIndex        =   126
            Top             =   1695
            Width           =   735
         End
         Begin VB.Label Label3 
            Caption         =   "Bags Det"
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
            Left            =   150
            TabIndex        =   94
            Top             =   3960
            Width           =   915
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "CEX. Invoice No."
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
            Height          =   480
            Index           =   1
            Left            =   150
            TabIndex        =   89
            Top             =   700
            Width           =   1455
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Despatch To"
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
            Index           =   29
            Left            =   150
            TabIndex        =   88
            Top             =   3090
            Width           =   1170
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Rem Time"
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
            Height          =   480
            Index           =   1
            Left            =   4800
            TabIndex        =   82
            Top             =   2520
            Width           =   585
            WordWrap        =   -1  'True
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Prep. Time"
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
            Height          =   480
            Index           =   10
            Left            =   3240
            TabIndex        =   81
            Top             =   2505
            Width           =   630
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Bank"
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
            Index           =   10
            Left            =   4425
            TabIndex        =   73
            Top             =   2130
            Width           =   465
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Payment  Mode"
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
            Height          =   480
            Index           =   9
            Left            =   120
            TabIndex        =   72
            Top             =   2040
            Width           =   885
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Customer"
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
            Index           =   4
            Left            =   150
            TabIndex        =   71
            Top             =   1250
            Width           =   855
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
            Index           =   2
            Left            =   4425
            TabIndex        =   70
            Top             =   285
            Width           =   435
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Invoice No."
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
            Index           =   0
            Left            =   150
            TabIndex        =   69
            Top             =   285
            Width           =   1005
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Delivery Date"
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
            Index           =   32
            Left            =   150
            TabIndex        =   68
            Top             =   2550
            Width           =   1230
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Credit days"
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
            Index           =   33
            Left            =   6540
            TabIndex        =   67
            Top             =   2550
            Width           =   1020
            WordWrap        =   -1  'True
         End
      End
      Begin VB.CheckBox chk_duty 
         Caption         =   "Less Duty"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   -69630
         TabIndex        =   85
         Top             =   2940
         Width           =   1125
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   800
      Left            =   3060
      Top             =   2355
   End
   Begin VB.Frame Frame6 
      Height          =   5595
      Left            =   240
      TabIndex        =   44
      Top             =   1035
      Visible         =   0   'False
      Width           =   11835
      Begin VB.CommandButton lovcancel 
         Caption         =   "&Cancel"
         DownPicture     =   "ScrapInvoice.frx":00E8
         Height          =   615
         Left            =   4740
         Picture         =   "ScrapInvoice.frx":04CA
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   4110
         Width           =   1185
      End
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "ScrapInvoice.frx":089D
         Height          =   660
         Left            =   3075
         Picture         =   "ScrapInvoice.frx":0C83
         Style           =   1  'Graphical
         TabIndex        =   46
         Top             =   4110
         Width           =   1185
      End
      Begin listacx.codelist ksldesc1 
         Height          =   3345
         Left            =   930
         TabIndex        =   45
         Top             =   630
         Width           =   7365
         _ExtentX        =   12991
         _ExtentY        =   5900
         caption         =   ""
      End
      Begin VB.Label listlb 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000002&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Caption"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   315
         Left            =   45
         TabIndex        =   48
         Top             =   120
         Width           =   9105
      End
   End
   Begin VB.Frame Buttonframe 
      Height          =   705
      Left            =   0
      TabIndex        =   39
      Top             =   -120
      Width           =   16290
      Begin VB.CommandButton BUTTON 
         Height          =   550
         Index           =   3
         Left            =   5280
         Picture         =   "ScrapInvoice.frx":1049
         Style           =   1  'Graphical
         TabIndex        =   129
         ToolTipText     =   "GST Transaction Invoice"
         Top             =   140
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   570
         Index           =   12
         Left            =   4770
         Picture         =   "ScrapInvoice.frx":148B
         Style           =   1  'Graphical
         TabIndex        =   111
         ToolTipText     =   "Exit"
         Top             =   100
         Width           =   510
      End
      Begin VB.CommandButton BUTTON 
         CausesValidation=   0   'False
         DownPicture     =   "ScrapInvoice.frx":18CD
         Height          =   550
         Index           =   11
         Left            =   5820
         Picture         =   "ScrapInvoice.frx":1D17
         Style           =   1  'Graphical
         TabIndex        =   110
         ToolTipText     =   "Exit"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "ScrapInvoice.frx":20AC
         Height          =   550
         Index           =   9
         Left            =   3720
         Picture         =   "ScrapInvoice.frx":23B6
         Style           =   1  'Graphical
         TabIndex        =   109
         ToolTipText     =   "Save"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Cancel          =   -1  'True
         DownPicture     =   "ScrapInvoice.frx":2758
         Height          =   550
         Index           =   10
         Left            =   4245
         Picture         =   "ScrapInvoice.frx":2A62
         Style           =   1  'Graphical
         TabIndex        =   108
         ToolTipText     =   "Cancel "
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "ScrapInvoice.frx":2DDE
         Height          =   550
         Index           =   8
         Left            =   3195
         Picture         =   "ScrapInvoice.frx":3228
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Last Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "ScrapInvoice.frx":358A
         Height          =   550
         Index           =   7
         Left            =   2670
         Picture         =   "ScrapInvoice.frx":39D4
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Previous Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "ScrapInvoice.frx":3D24
         Height          =   550
         Index           =   1
         Left            =   6360
         Picture         =   "ScrapInvoice.frx":402E
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Modify"
         Top             =   120
         Visible         =   0   'False
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "ScrapInvoice.frx":43A8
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
         Left            =   555
         Picture         =   "ScrapInvoice.frx":46B2
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Delete"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "ScrapInvoice.frx":4A4E
         Height          =   550
         Index           =   5
         Left            =   1620
         Picture         =   "ScrapInvoice.frx":4E98
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "First Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "ScrapInvoice.frx":51FD
         Height          =   550
         Index           =   0
         Left            =   45
         Picture         =   "ScrapInvoice.frx":5507
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Add"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "ScrapInvoice.frx":589A
         Height          =   550
         Index           =   6
         Left            =   2145
         Picture         =   "ScrapInvoice.frx":5CE4
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Next Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "ScrapInvoice.frx":6031
         Height          =   550
         Index           =   4
         Left            =   1080
         Picture         =   "ScrapInvoice.frx":633B
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Find"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   550
         Index           =   13
         Left            =   6960
         Picture         =   "ScrapInvoice.frx":66D0
         Style           =   1  'Graphical
         TabIndex        =   107
         ToolTipText     =   "Yarn Confirmation Slip"
         Top             =   120
         Visible         =   0   'False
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
         Left            =   8520
         TabIndex        =   41
         Top             =   270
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
         Left            =   11040
         TabIndex        =   40
         Top             =   270
         Width           =   630
      End
   End
   Begin TabDlg.SSTab SSTab4 
      Height          =   4095
      Left            =   12360
      TabIndex        =   130
      Top             =   975
      Visible         =   0   'False
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   7223
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      TabCaption(0)   =   "Tab 0"
      TabPicture(0)   =   "ScrapInvoice.frx":6B12
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame11"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Command1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      Begin VB.CommandButton Command1 
         Caption         =   "&CANCEL"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1440
         TabIndex        =   134
         Top             =   3360
         Width           =   975
      End
      Begin VB.Frame Frame11 
         Caption         =   "Print Type"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3855
         Left            =   120
         TabIndex        =   131
         Top             =   120
         Width           =   3615
         Begin VB.CommandButton CmdDSCSignView 
            Caption         =   "&Print with DSC Sign"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   2400
            TabIndex        =   151
            Top             =   3240
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.ListBox List1 
            Height          =   2985
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   133
            Top             =   240
            Width           =   3375
         End
         Begin VB.CommandButton Command3 
            Caption         =   "&Ok"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   240
            TabIndex        =   132
            Top             =   3240
            Width           =   975
         End
      End
   End
   Begin VB.Frame Frame9 
      Height          =   1695
      Left            =   12000
      TabIndex        =   144
      Top             =   6600
      Visible         =   0   'False
      Width           =   7170
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   630
         Left            =   120
         MaxLength       =   150
         TabIndex        =   147
         Top             =   540
         Width           =   6915
      End
      Begin VB.CommandButton cmdremcancel 
         Caption         =   "&Cancel"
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
         Left            =   3555
         TabIndex        =   146
         Top             =   1200
         Width           =   900
      End
      Begin VB.CommandButton cmdremok 
         Caption         =   "&Ok"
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
         Left            =   2355
         TabIndex        =   145
         Top             =   1185
         Width           =   900
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         Caption         =   "Cancellation Remarks"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   0
         TabIndex        =   148
         Top             =   90
         Width           =   7125
      End
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap Invoice"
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
      Left            =   225
      TabIndex        =   49
      Top             =   630
      Width           =   1755
   End
End
Attribute VB_Name = "ScrapInvoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ROWID As Integer
Dim ITamt As Double
Dim ITSCamt As Double
Dim RSPARA As Recordset
Dim SLNO As Integer
Dim bank As String
Dim tot As Double
Dim totass, totbed, tottax, totsc, totinvamt, oth, hsamt, TotTaxableVal, TotPackChrg_Amt As Double
Dim AssValue, BedAmt, AedAmt, TaxAmt, ScAmt As Double
Dim EduAmt As Double
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim QryRS As Recordset
Dim WithEvents ADOSECONDARYRS As Recordset
Attribute ADOSECONDARYRS.VB_VarHelpID = -1
Dim rate As Double
Dim Rs As Recordset
Dim rs1 As Recordset
Dim RS2 As Recordset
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
Dim tcsflg1 As Boolean
Dim PackChargflg, PackChargTcs As Boolean
Dim errflg, CHFLG, CESSFLG, DUTYFLG, TAXFLG As Boolean
Dim NettRExR, NettR, ExR, PackNo, invamt, DBED, DAED, Charity, cess, Bed, Aed, Tax, SurCharge, Insur, Rndoff, Assval, TotAmt, TCSamt, ectcsamt, HStcsamt As Double
Dim frmFa As New frmFaPostingVerification
Dim CGSTAMT As Double
Dim IGSTAMT As Double
Dim SGSTAMT As Double
Dim IGSTFLG As String
Dim STCODE As String
Dim ItemRate As Double
Dim HSNId As String
Dim Canflg, DelFlg As String '10-12-2020

  Private Enum TErrorCorretion
    QualityLow
    QualityMedium
    QualityStandard
    QualityHigh
End Enum

Private Declare Sub GenerateBMP _
                Lib "quricol32.dll" _
                Alias "GenerateBMPW" ( _
                ByVal FileName As Long, _
                ByVal Text As Long, _
                ByVal Margin As Long, _
                ByVal Size As Long, _
                ByVal Level As TErrorCorretion)
                
                
Private Declare Function ShellExecute Lib "shell32.dll" _
    Alias "ShellExecuteA" _
   (ByVal hWnd As Long, _
    ByVal lpOperation As String, _
    ByVal lpFile As String, _
    ByVal lpParameters As String, _
    ByVal lpDirectory As String, _
    ByVal nShowCmd As Long) As Long




Private Sub CanDelQry()
    BlnRoundoff = False
        If Canflg = "Y" Then
            errflg = False
            desc.Caption = "Cancellation"
    '        db.BeginTrans
            Call adddelmod(BUTTON)
            Buttonframe.Enabled = False
            Frame8.Visible = False
        ElseIf Canflg = "N" Then
    '        Opt = "del"
            errflg = False
            desc.Caption = "Deletion"
            Call adddelmod(BUTTON)
            Frame8.Visible = False
        End If
 
            Call VaildAdd("del")
            If Addallow = False Then Exit Sub
            If Record_Exists("IG_WINVHD  where divcode ='" & Divcode & "'") = False Then Exit Sub
            
            Opt = "del"
            
            
              LookUp.clear = True
'              LookUp.query = "SELECT Inv_type""InvoiceType"",A.INVONO""InvoiceNo"",invdt""Date"",slname""Customer"" from ig_winvhd a,FA_SLMAS B WHERE A.PARTY_CODE=B.SLCODE AND A.DIVCODE='" & divcode & "' and invdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' AND isnull(AppFlg,'N')<>'Y' "
        '04-12-2020 changed
              If Canflg = "Y" Then
'                LookUp.query = "SELECT Inv_type""InvoiceType"",A.INVONO""InvoiceNo"",invdt""Date"",slname""Customer"" from ig_winvhd a,FA_SLMAS B WHERE A.PARTY_CODE=B.SLCODE AND A.DIVCODE='" & divcode & "' and invdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' AND isnull(AppFlg,'N')<>'Y' and isnull(Cancelled,'N')<>'Y' and a.invono not in(select distinct t.inv_no from ig_woutpassdt t where a.divcode=t.divcode and a.inv_type=t.inv_tye and a.invono=t.inv_no ) "
                ''''10-01-2024 changed
                'LookUp.query = "SELECT Inv_type""InvoiceType"",A.INVONO""InvoiceNo"",invdt""Date"",slname""Customer"" from ig_winvhd a,FA_SLMAS B WHERE A.PARTY_CODE=B.SLCODE AND A.DIVCODE='" & divcode & "' and invdt= '" & Format(pdate, "yyyy-mm-dd") & "'   AND isnull(AppFlg,'N')<>'Y' and isnull(Cancelled,'N')<>'Y' and a.invono not in(select distinct t.inv_no from ig_woutpassdt t where a.divcode=t.divcode and a.inv_type=t.inv_tye and a.invono=t.inv_no ) "
                Set RsGet = New Recordset
                RsGet.Open "Select getdate()-1", DB
                
                strdt = Format(RsGet(0), "yyyy-MM-dd HH:MM")
                INVDT = Format(pdate, "yyyy-MM-dd " & Format(strdt, "HH:MM") & "")
        
                LookUp.query = " SELECT Inv_type""InvoiceType"",A.INVONO""InvoiceNo"",invdt""Date"",slname""Customer"" from ig_winvhd a,FA_SLMAS B WHERE A.PARTY_CODE=B.SLCODE AND A.DIVCODE='" & Divcode & "' and invdt>= '" & Format(strdt, "yyyy-mm-dd") & "'   AND isnull(AppFlg,'N')<>'Y' and isnull(Cancelled,'N')<>'Y' AND ISNULL(Irn_No,'')<>'' and a.invono not in(select distinct t.inv_no from ig_woutpassdt t where a.divcode=t.divcode and a.inv_type=t.inv_tye and a.invono=t.inv_no and t.divcode='" & Divcode & "' ) " & _
                               " and a.invono in (select Einv.INV_NO from IG_WEinvoice Einv where a.divcode=einv.divcode and a.invono=einv.inv_no and a.inv_Type=einv.inv_type and a.invdt=einv.date and einv.divcode='" & Divcode & "' and isnull(ack_no,'')<>'' and Ack_Date >=   (DateAdd(HH, -24,'" & INVDT & "'))) "
              ElseIf DelFlg = "Y" Then
                LookUp.query = "SELECT Inv_type""InvoiceType"",Max(A.INVONO)""InvoiceNo"",Max(invdt)""Date"",slname""Customer"" from ig_winvhd a,FA_SLMAS B WHERE A.PARTY_CODE=B.SLCODE AND A.DIVCODE='" & Divcode & "' and invdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' AND isnull(AppFlg,'N')<>'Y'  and isnull(Cancelled,'N')<>'Y' and isnull(Cancelled,'N')<>'Y' and a.invono not in(select distinct t.inv_no from ig_woutpassdt t where a.divcode=t.divcode and a.inv_type=t.inv_tye and a.invono=t.inv_no )  group by Inv_type,slname "
              End If
              
              LookUp.DefCol = "InvoiceNo"
              LookUp.ALIGN = "1000,1500,1500,4500"
              LookUp.Caption = "Invoice Detail Listing"
              LookUp.Show vbModal
              
              If LookUp.Cancel = False Then
                    desc.Caption = "Deletion"
                    Call moddel(LookUp.Fields(1), LookUp.Fields(2), LookUp.Fields(0))
                    LookUp.clear = True
'                    Exit Sub
              Else
                    Frame9.Visible = False
                    Call BUTTON_Click(10)
'                    Exit Sub
              End If
            
            If Canflg = "Y" And LookUp.Cancel = False Then
                        Frame8.Visible = False
                        Buttonframe.Enabled = True
                        Frame9.Left = 6000
                        Frame9.Top = 3500
                        Frame9.Visible = True
                        Frame9.ZOrder
                        Text1.Text = ""
                        Text1.Locked = False
                        Text1.SetFocus
            Else
                        Frame8.Visible = False
                        Buttonframe.Enabled = True
                        Frame9.Visible = False
            End If
              

End Sub

Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error GoTo adoPrimaryRS_MoveComplete_Error

    If Opt <> "add" Then
            stbar.Panels(2).Text = "Record " & CStr(adoPrimaryRS.AbsolutePosition) & " of " & CStr(adoPrimaryRS.RecordCount)
    End If
    If adoPrimaryRS.RecordCount = 0 Then
             stbar.Panels(2).Text = "No Records Found"
    End If
    
    If adoPrimaryRS.RecordCount > 0 Then
    If Not (adoPrimaryRS.BOF Or adoPrimaryRS.EOF) Then
        If IsNull(adoPrimaryRS(1)) = False Then
            txtfields(1).Text = Mid$(adoPrimaryRS(1), 2, 8)
            txtfields(6).Text = adoPrimaryRS("party_code")
            
            
        End If
        If adoPrimaryRS("pay_mode") = "D" Then
            Combo1(0).Text = "D-Direct"
        ElseIf adoPrimaryRS("pay_mode") = "A" Then
            Combo1(0).Text = "A-Demand Acceptence"
        ElseIf adoPrimaryRS("pay_mode") = "P" Then
            Combo1(0).Text = "P-Demand Payment"
        End If
        If adoPrimaryRS!LESS_DUTY = "Y" Then
            chk_duty.value = 1
        Else
            chk_duty.value = 0
        End If
        
        If adoPrimaryRS("IsServiceInvoice") = "Y" Then
            Combo2.Text = "Y-YES"
        Else
             Combo2.Text = "N-NO"
        End If
        
        MaskEdBox1(0).Text = IIf(IsNull(adoPrimaryRS("invdt")), "__/__/____", Format(adoPrimaryRS("invdt"), "dd/mm/yyyy"))
        MaskEdBox1(2).Text = IIf(IsNull(adoPrimaryRS("del_date")), "__/__/____", Format(adoPrimaryRS("del_date"), "dd/mm/yyyy"))
        MaskEdBox1(3).Text = IIf(IsNull(adoPrimaryRS("lrdate")), "__/__/____", Format(adoPrimaryRS("lrdate"), "dd/mm/yyyy"))
        If UCase(CustId) <> "COTTON" And GSTRDBNAME <> "SRG" Then
            MaskEdBox1(1).Text = IIf(IsNull(adoPrimaryRS("podate")), "__/__/____", Format(adoPrimaryRS("podate"), "dd/mm/yyyy"))
        End If
    End If
    End If
Exit Sub
adoPrimaryRS_MoveComplete_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure adoPrimaryRS_MoveComplete of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub BUTTON_Click(Index As Integer)
On Error GoTo BUTTON_Click_Error
    Select Case Index
      Case 3
        List1.clear
        Screen.MousePointer = 11
        rfooter = ""
        SSTab1.Visible = True
        Set repfrs = New Recordset
        If UCase(CustId) = "KUMARAGIRI" Then
            repfrs.Open "SELECT DISTINCT  DESCRIPTION FROM IG_PRINTTYPE   ORDER BY DESCRIPTION", DB, adOpenStatic
        Else
            repfrs.Open "SELECT DISTINCT  DESCRIPTION FROM WVG_PRINTTYPE  WHERE DIVCODE='" & Divcode & "' ORDER BY DESCRIPTION", DB, adOpenStatic
        End If
        If repfrs.RecordCount > 0 Then
             FileAvailable = "N"
            Set fso = New FileSystemObject
            i = 0
            Do While Not repfrs.EOF
            List1.AddItem repfrs(0)
            If UCase(CustId) = "KUMARAGIRI" Then
                List1.Selected(i) = True
                If FileAvailable = "N" Then
                    Set Rs = New Recordset
                    Rs.Open "exec Ksp_Invoice_DSCSignFile '" & Divcode & "','" & Trim(txtfields(5).Text) & "','" & Trim(txtfields(1).Text) & "','" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "','" & Trim(txtfields(6).Text) & "','" & repfrs(0) & "','SCRAP'", DB, adOpenStatic
                    If Not Rs.EOF Then
                        If IsNull(Rs(0)) = False Then
                            sFilePath = Replace(Rs(0), "\\", "\")
                            sFile = sFilePath
                            If fso.FileExists(sFilePath) Then
                                FileAvailable = "Y"
                                CmdDSCSignView.Visible = True
                            End If
                                
                        End If
                    End If
                End If
            ElseIf UCase(CustId) = "SKS" Then
                List1.Selected(i) = True
            End If
                
            repfrs.MoveNext
            i = i + 1
            Loop
        Else
            MsgBox "No Print Type!!"
        End If
        Screen.MousePointer = 0
        SSTab4.Visible = True
        
        Case 0  'Addition
            Call VaildAdd("add", "ig_winvhd", "invdt")
            If Addallow = False Then Exit Sub
            Opt = "add"
            
            If Record_Exists("ig_scraptype where divcode='" & Divcode & "'", "Please Define the Scrap type") = False Then Exit Sub
            
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "select divcode,invono,invdt,party_code,party_name,pay_mode,del_date,credit_day,bank,carr_code,lr_number,lrdate,cons_add1,cons_add2,cons_add3,cons_add4,prep_time,rem_time,matl_value,bed_amt,aed_amt,tax,sc_amt,totalamt,vehicleno,EDU_CESSAMT,less_duty,Cess_amt,ITAMT,ITSCAMT,DESPATCH_TO,inv_type,cex_inv_type,cex_inv_no,roundoff,Others,HS_CESSAMT,BAGS_DET,tax_code,TCS_AMT,EDUCESS_TCSAMT,HSCESS_TCSAMT,Remarks,Educess_tcsPer,hscess_tcsPer,tcs_Per,TCSAssValue,TCSToTValue,CGSTAMT,SGSTAMT,IGSTAMT,RCM,podate,Total_Quantity,Entry_Date,Entry_UserID,IsServiceInvoice,Del_Code,pack_chrg,TaxableValue from ig_winvhd where 1=2", DB, adOpenStatic, adLockBatchOptimistic
            
            Set ADOSECONDARYRS = New Recordset
            ADOSECONDARYRS.Open "select divcode,invono,prod_code,prod_desc,Rate,qty,amount,bed_per,bed_amt,aed_per,aed_amt,st_per,st_amt,sc_per,sc_amt,IT_PER,IT_AMT,ITSC_PER,ITSC_AMT,totalamt,INVSNO,EDU_CESSPER,EDU_CESSAMT,Cess_per,Cess_amt,inv_type,Others,HS_CESSPER,HS_CESSAMT,TCS_PER,TCS_AMT,EDUCESS_TCSPER,EDUCESS_TCSAMT,HSCESS_TCSPER,HSCESS_TCSAMT,HSN ""HSN Code"",CGSTPER ""CGST %"",CGSTAMT ""CGST Amt"",SGSTPER ""SGST %"",SGSTAMT ""SGST Amt"",IGSTPER ""IGST %"",IGSTAMT ""IGST Amt"",PackChrg_Amt,TaxableValue,GST_ID from ig_winvdt where 1=2", DB, adOpenStatic, adLockBatchOptimistic
            
            adoPrimaryRS.AddNew
            ADOSECONDARYRS.AddNew
            
            
            Set grdDataGrid.DataSource = ADOSECONDARYRS
            grdDataGrid.EditActive = True
            grdDataGrid.AllowAddNew = True
            grdDataGrid.AllowUpdate = True
            Call bindcontls
            Call ENABLCONTLS
            Call gridalign
            Combo1(0).Text = "D-Direct"
            CMBRCM.Text = "N-NO"
            Combo2.Text = "N-NO"
            Call adddelmod(BUTTON)
            desc.Caption = "Addition"
           'txtfields(1).Locked = True
            txtfields(40).Text = "" 'ass.value
            txtfields(43).Text = "" 'bed
            txtfields(45).Text = "" 'tax
            txtfields(46).Text = "" 'surcharge
            txtfields(47).Text = "" 'Invoice
            txtfields(0).Text = "" 'EDU CESS
            MaskEdBox1(0).Text = Format(pdate, "dd/mm/yyyy")
            MaskEdBox1(0).Enabled = False
            MaskEdBox1(2).Text = Format(pdate, "dd/mm/yyyy")
            MaskEdBox1(3).Text = Format(pdate, "dd/mm/yyyy")
            SSTab1.Tab = 0
            txtfields(36).Text = Mid$(Time, 1, 8)
            txtfields(37).Text = Mid$(Time, 1, 8)
            txtTaxCode.Text = ""
            txtfields(16).Text = ""
            txtfields(7).Text = ""
            txtfields(14).Text = ""
            txtfields(30).Text = ""
            If Record_Exists("ig_invtype where divcode='" & Divcode & "' ", "Please Define Invoice Type") = False Then
                Call BUTTON_Click(10)
                Exit Sub
            End If
            stbar.Panels(2).Text = "Select the Invoice Type From Listing"
            LookUp.clear = True
            LookUp.query = "select inv_type""Invoice Type"",Description from ig_invtype where divcode='" & Divcode & "' and (DESCRIPTIoN  like '%SCRAP%' OR DESCRIPTION  like '%SPARES%' OR DESCRIPTION  like '%SERVICE%' OR DESCRIPTION  like '%SECONDARY%') "
            LookUp.DefCol = "Description"
            LookUp.ALIGN = "1500,4500"
            LookUp.Caption = "Invoice Type Listing"
            LookUp.Show vbModal
            If LookUp.Cancel = False Then
                    '' 14 -01-2026 command by Annamalai S
''                   Set rs3 = New Recordset
''                    rs3.Open "select isnull(max(invono),0) from ig_winvhd where invdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' and divcode='" & divcode & "'", DB, adOpenStatic, adLockReadOnly
''                    If rs3(0).value > 0 Then
''                        txtfields(1).Text = CInt(Format(yfdate, "YY")) & Padl(Val(CDbl(Mid$(rs3(0), 2, 8)) + 1), 7, "0")
''                    Else
''                        txtfields(1).Text = CInt(Format(yfdate, "YY")) & Padl(rs3(0) + 1, 7, "0")
''                    End If
                    
                  txtfields(5).Text = LookUp.Fields(0)
                  DocNoGrp = 0
                  divgrp = ""
                  Set rsg = New Recordset
                  rsg.Open "SELECT DocNoGrp,ISNULL(DIVGRP,'')DIVGRP from ig_doccontrol where DOC_REF='" & txtfields(5).Text & "' AND  doc_type='I' and divcode = '" & Divcode & "' AND YEAR_NO='" & YearNo & "'", DB, adOpenStatic
                  If rsg.RecordCount > 0 Then
                      DocNoGrp = rsg("DOCNOGRP")
                      divgrp = rsg("DIVGRP")
                  End If
                  Set Rs = New Recordset
                  Rs.Open "Select ISNULL(max(LAST_NO),0) from ig_doccontrol where divcode='" & Divcode & "' and  DOC_TYPE='I' and DOC_REF='" & txtfields(5).Text & "' AND DOCNOGRP=" & DocNoGrp & " AND YEAR_NO='" & Right(Year(yfdate), 2) & "'", DB
    
                  docno = YearNo & Padl(CStr(Rs(0) + 1), 6, "0")
                  txtfields(1).Text = docno
                  
                  Set rsgg = New Recordset
                  rsgg.Open "SELECT isnull(CEX_LASTNO,0)""CEX_LASTNO"",ISNULL(CEXNOGRP,0)""CEXNOGRP"",isnull(divgrp,'')divgrp FROM IG_DOCCONTROL WHERE DOC_REF='" & txtfields(5).Text & "' AND DOC_TYPE='I' AND DIVCODE='" & Divcode & "' AND YEAR_NO='" & Right(yfdate, 2) & "'", DB, adOpenStatic
                  
                  If rsgg.RecordCount > 0 Then
                      If rsgg(1) = 0 Then
                            txtfields(9).Text = txtfields(5).Text
                            txtfields(8).Text = txtfields(1).Text
                      Else
                            txtfields(9).Text = txtfields(5).Text
                            DocNoGrp = YearNo & Padl(CStr(rsgg(0) + 1), 6, "0")
                            txtfields(8).Text = DocNoGrp
                      End If
                  Else
                      txtfields(9).Text = txtfields(5).Text
                      'txtfields(8).Text = txtfields(1).Text
                  End If
                  LookUp.clear = True
                  txtfields(6).SetFocus
            Else
                   Call BUTTON_Click(10)
                   Exit Sub
            End If
            Call InvoiceNoGeneration
            Exit Sub
            
    Case 1  'modification
            Call VaildAdd("mod")
            If Addallow = False Then Exit Sub
            
            If Record_Exists("IG_WINVHD  where divcode ='" & Divcode & "' and invdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "'") = False Then Exit Sub
            Opt = "mod"
              LookUp.clear = True
              LookUp.query = "SELECT Inv_type""InvoiceType"",A.INVONO""InvoiceNo"",invdt""Date"",slname""Customer"",b.slcode from ig_winvhd a,FA_SLMAS B WHERE A.PARTY_CODE=B.SLCODE AND A.DIVCODE='" & Divcode & "' and invdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' AND isnull(AppFlg,'N')<>'Y' "
              LookUp.DefCol = "InvoiceNo"
              LookUp.ALIGN = "1000,1500,1500,4500,1"
              LookUp.Caption = "Invoice Detail Listing"
              LookUp.Show vbModal
              
              If LookUp.Cancel = False Then
                    desc.Caption = "Modification"
                    
                    Set rs1 = New Recordset
                     rs1.Open "SELECT isnull(GSTSTATECODE,'0') GSTSTATECODE,isnull(GSTINNO,'') GSTINNO FROM FA_SLMAS   WHERE SLCODE='" & Trim(LookUp.Fields("slcode")) & "' ", DB
                     If rs1.EOF Then
                     'If RS1("GSTSTATECODE") = 0 Then
                          MsgBox "PLEASE ENTER GST STATE CODE IN CUSTOMER MASTER ", vbInformation, head
                          Call BUTTON_Click(10)
                         Exit Sub
                    ' End If
                     Else
                     If rs1("GSTINNO") = "" Then
                          MsgBox "PLEASE ENTER GST NO IN CUSTOMER MASTER ", vbInformation, head
                          Call BUTTON_Click(10)
                         Exit Sub
                     End If
                     
                     If rs1("GSTSTATECODE") = "0" Then
                          MsgBox "PLEASE ENTER GST STATE CODE IN CUSTOMER MASTER ", vbInformation, head
                          Call BUTTON_Click(10)
                         Exit Sub
                     End If
                     STCODE = rs1("GSTSTATECODE")
                     txtfields(110).Text = rs1("GSTSTATECODE")
                     txtfields(109).Text = rs1("GSTINNO")
                      
                     End If
                     
                     
                     Set rs1 = New Recordset
                     rs1.Open "SELECT A.GSTSTATECODE FROM PP_DIVMAS A INNER JOIN FA_SLMAS B ON  A.GSTSTATECODE=B.GSTSTATECODE  WHERE A.DIVCODE='" & Divcode & "' and a.gststatecode='" & STCODE & "'", DB
                     If Not rs1.EOF Then
                     IGSTFLG = "Y"
                     TAXFLG = True
                     Else
                     IGSTFLG = "N"
                     TAXFLG = True
                     End If
                     
                    
                    
                    Call moddel(LookUp.Fields(1), LookUp.Fields(2), LookUp.Fields(0))
                    LookUp.clear = True
                    Exit Sub
              Else
                    Call BUTTON_Click(10)
                    Exit Sub
              End If
    Case 2 '10-12-2020  cancel option add

        Buttonframe.Enabled = False
        Frame8.Left = 6000
        Frame8.Top = 3500
        Frame8.Visible = True
        Frame8.ZOrder
        If Option1.Enabled Then Option1.value = True Else Option2.value = True
        cmdCanDelOk.SetFocus
        Canflg = ""
        DelFlg = ""
        Exit Sub
        
    Case 2  'deletion
            Call VaildAdd("del")
            If Addallow = False Then Exit Sub
            If Record_Exists("IG_WINVHD  where divcode ='" & Divcode & "'") = False Then Exit Sub
            Opt = "del"
              LookUp.clear = True
'              LookUp.query = "SELECT Inv_type""InvoiceType"",A.INVONO""InvoiceNo"",invdt""Date"",slname""Customer"" from ig_winvhd a,FA_SLMAS B WHERE A.PARTY_CODE=B.SLCODE AND A.DIVCODE='" & divcode & "' and invdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' AND isnull(AppFlg,'N')<>'Y' "
        '04-12-2020 changed
              LookUp.query = "SELECT Inv_type""InvoiceType"",A.INVONO""InvoiceNo"",invdt""Date"",slname""Customer"" from ig_winvhd a,FA_SLMAS B WHERE A.PARTY_CODE=B.SLCODE AND A.DIVCODE='" & Divcode & "' and invdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' AND isnull(AppFlg,'N')<>'Y' and a.invono  not    in (select distinct t.inv_no from ig_woutpassdt t where a.divcode=t.divcode and a.inv_type=t.inv_tye and a.invono=t.inv_no ) "
              LookUp.DefCol = "InvoiceNo"
              LookUp.ALIGN = "1000,1500,1500,4500"
              LookUp.Caption = "Invoice Detail Listing"
              LookUp.Show vbModal
              
              If LookUp.Cancel = False Then
                    desc.Caption = "Deletion"
                    Call moddel(LookUp.Fields(1), LookUp.Fields(2), LookUp.Fields(0))
                    LookUp.clear = True
                    Exit Sub
              Else
                    Call BUTTON_Click(10)
                    Exit Sub
              End If
   Case 4  'Find
            If Record_Exists("IG_WINVHD  where divcode ='" & Divcode & "'") = False Then Exit Sub
            Opt = "find"
           LookUp.clear = True
              LookUp.query = "SELECT Inv_type""InvoiceType"",A.INVONO""InvoiceNo"",invdt""Date"",slname""Customer"" from ig_winvhd a,FA_SLMAS B WHERE A.PARTY_CODE=B.SLCODE AND A.DIVCODE='" & Divcode & "' and invdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "'"
              LookUp.DefCol = "InvoiceNo"
              LookUp.ALIGN = "1000,1500,1500,4500"
              LookUp.Caption = "Invoice Detail Listing"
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
        If Opt = "add" Or Opt = "mod" Then
        
            If Left(Combo2.Text, 1) <> "N" And Left(Combo2.Text, 1) <> "Y" Then
                MsgBox "Please Select Type of Invoice  ", vbInformation, head
                Combo2.SetFocus
                Exit Sub
            End If
            If txtfields(13).Text = "" Then
                MsgBox "Please Select Despact To ", vbInformation, head
                txtfields(13).SetFocus
                Exit Sub
            End If
  
            If Val(txtfields(44).Text) <> (Val(txtfields(110).Text) + Val(txtfields(109).Text) + Val(txtfields(108).Text)) Then
                MsgBox "GST Amount Not Matched With Splitted GST", vbInformation, head
                Exit Sub
            End If
            
            If txtfields(29).Text = "" Then
                MsgBox "Carrier should not be empty", vbInformation, head
                txtfields(29).SetFocus
                Exit Sub
            End If
        End If
        
        If Opt = "add" Or Opt = "mod" Then
            If Val(txtfields(19).Text) > 0 Then
                Set RsPrm = New Recordset
                RsPrm.Open "Select isnull(salapp,'N') FALink  from fa_param ", DB, adOpenStatic
                
                Set RsItyp = New Recordset
                RsItyp.Open "Select isnull(fa_transfer,'N') FATransFlg from ig_invtype  where divcode='" & Divcode & "' and inv_type='" & Trim(txtfields(5).Text) & "'", DB, adOpenStatic
                
                If RsPrm("FALink") = "Y" And RsItyp("FATransFlg") = "Y" Then
                
                    Set Rs222 = New Recordset
                    Rs222.Open "select isnull(a.Org_type,'') Org_type,isnull(pan,'') pan from fa_slmas a inner join FA_org_type b on a.ORG_TYPE=b.ORG_TYPE where a.slcode='" & Trim(txtfields(6).Text) & "'", DB, adOpenStatic
                    If Rs222.EOF Then
                        MsgBox "Organization Type is not mapped in Customer Master !!! Please Map Organization Type for selected Customer", vbInformation, head
                        Exit Sub
                    End If
            
                    Set Rs222 = New Recordset
                    Rs222.Open "select isnull(b.glcode,'') TDSGL from fa_slmas a inner join fa_tds_gl b on a.ORG_TYPE=b.ORG_TYPE where a.slcode='" & Trim(txtfields(6).Text) & "' ", DB, adOpenStatic
                    If Rs222.EOF Then
                        MsgBox "Please Map GL Code/Organization Type for selected Customer", vbInformation, head
                        Exit Sub
                    End If
                End If
            End If
        End If
              
        
        If Opt = "add" Then
            ADOSECONDARYRS.MoveFirst
            Do While Not ADOSECONDARYRS.EOF
                If grdDataGrid.Columns(2).value = "" And grdDataGrid.Columns(3).value = "" Then
                    ADOSECONDARYRS.Delete adAffectCurrent
                Else
                    If Trim(grdDataGrid.Columns(44).Text) <> "" Then
                        Set rsch = New Recordset
                        rsch.Open "select Tax_code 'Tax Code',Description,St_per 'ST %',Itcper 'ITC %' from ig_tax where taxStatus='Y' and tax_code='" & Trim(grdDataGrid.Columns(44).Text) & "'", DB, adOpenStatic
                        If rsch.EOF Then
                            MsgBox "The selected GST ID is not an active ID. Please check and select an active GST ID", vbInformation
                            grdDataGrid.EditActive = True
                            Screen.MousePointer = 0
                            Exit Sub
                        End If
                    End If
                    
                
                End If
                 ADOSECONDARYRS.MoveNext
            Loop
            If ADOSECONDARYRS.RecordCount = 0 Then
                MsgBox "Please enter Scrap Details", vbInformation, head
                ADOSECONDARYRS.AddNew
                grdDataGrid.Col = 3
                grdDataGrid.SetFocus
                Exit Sub
            End If
            
            
            
            DocNoGrp = 0
            divgrp = ""
            Set rsg = New Recordset
            rsg.Open "SELECT DocNoGrp,ISNULL(DIVGRP,'')DIVGRP from ig_doccontrol where DOC_REF='" & txtfields(5).Text & "' AND  doc_type='I' and divcode = '" & Divcode & "' AND YEAR_NO='" & YearNo & "'", DB, adOpenStatic
            If rsg.RecordCount > 0 Then
                DocNoGrp = rsg("DOCNOGRP")
                divgrp = rsg("DIVGRP")
            End If
            Set Rs = New Recordset
            Rs.Open "Select ISNULL(max(LAST_NO),0) from ig_doccontrol where DOC_REF='" & txtfields(5).Text & "' AND  divcode='" & Divcode & "' and  DOC_TYPE='I'  AND DOCNOGRP=" & DocNoGrp & " AND YEAR_NO='" & Right(Year(yfdate), 2) & "'", DB
            Set tt = New Recordset
            tt.Open "select invnoedit from ig_wparam where divcode='" & Divcode & "'", DB
            If Not tt.EOF Then
                If IsNull(tt(0)) = False And tt(0) = "N" Then
                    docno = YearNo & Padl(CStr(Rs(0) + 1), 6, "0")
                    txtfields(1).Text = docno
                    Set rsgg = New Recordset
                    rsgg.Open "SELECT isnull(CEX_LASTNO,0)""CEX_LASTNO"",ISNULL(CEXNOGRP,0)""CEXNOGRP"",isnull(divgrp,'')divgrp FROM IG_DOCCONTROL WHERE DOC_REF='" & txtfields(5).Text & "' AND DOC_TYPE='I' AND DIVCODE='" & Divcode & "' AND YEAR_NO='" & Right(yfdate, 2) & "'", DB, adOpenStatic
                    If rsgg.RecordCount > 0 Then
                        If rsgg(1) = 0 Then
                            txtfields(9).Text = txtfields(5).Text
                            txtfields(8).Text = txtfields(1).Text
                        Else
                            txtfields(9).Text = txtfields(5).Text
                            DocNoGrp = YearNo & Padl(CStr(rsgg(0) + 1), 6, "0")
                            txtfields(8).Text = DocNoGrp
                        End If
                    Else
                        txtfields(9).Text = txtfields(5).Text
                        txtfields(8).Text = txtfields(1).Text
                    End If
                End If
            End If
            Call InvoiceNoGeneration
            
            adoPrimaryRS("aed_amt") = Val(adoPrimaryRS("aed_amt") & "")
            adoPrimaryRS(0) = Divcode
            'adoPrimaryRS(1) = CStr("S" & txtFields(1).Text)
            Set rs1 = New Recordset
            
            rs1.Open "SELECT year(start_date) as year1 FROM IG_TRANYEAR a WHERE year_code=(SELECT max(year_code) FROM IG_TRANYEAR b WHERE a.DIVCODE=b.divcode) AND DIVCODE='" & Divcode & "'", DB, adOpenStatic
            If rs1.RecordCount > 0 Then
               If Mid$(txtfields(1), 1, 2) = Mid(rs1("year1"), 3, 4) Then
'''                  adoPrimaryRS(1) = txtfields(1).Text
'''                  MsgBox Mid(rs1("year1"), 3, 4)
'''                  MsgBox "success"
               Else
                  MsgBox "Please check the Document Year", vbInformation, head
                  Exit Sub
               End If
            Else
               Call BUTTON_Click(10)
               Exit Sub
            End If
            
            
            adoPrimaryRS(1) = txtfields(1).Text
            
            
            adoPrimaryRS(2) = Format(MaskEdBox1(0).Text, "yyyy-mm-dd")
            adoPrimaryRS(2) = IIf(MaskEdBox1(0).Text = "__/__/____", Null, Format(MaskEdBox1(0).Text, "yyyy-mm-dd"))
            adoPrimaryRS("del_date") = IIf(MaskEdBox1(2).Text = "__/__/____", Null, Format(MaskEdBox1(2).Text, "yyyy-mm-dd"))
            adoPrimaryRS("lrdate") = IIf(MaskEdBox1(3).Text = "__/__/____", Null, Format(MaskEdBox1(3).Text, "yyyy-mm-dd"))
            adoPrimaryRS("party_code") = txtfields(6).Text
            adoPrimaryRS("party_name") = txtfields(7).Text
            adoPrimaryRS("Despatch_to") = txtfields(13).Text
            adoPrimaryRS("inv_type") = txtfields(5).Text
            adoPrimaryRS("cex_inv_no") = txtfields(8).Text
            adoPrimaryRS("cex_inv_type") = txtfields(9).Text
            adoPrimaryRS("Others") = txtfields(46).Text
            
            adoPrimaryRS("TCS_AMT") = txtfields(19).Text
            adoPrimaryRS("EDUCESS_TCSAMT") = txtfields(18).Text
            adoPrimaryRS("HSCESS_TCSAMT") = txtfields(17).Text
            
            adoPrimaryRS("tcs_Per") = Val(txtfields(21).Text)
            adoPrimaryRS("Educess_tcsPer") = Val(txtfields(22).Text)
            adoPrimaryRS("hscess_tcsPer") = Val(txtfields(23).Text)
            
            adoPrimaryRS("TCSAssValue") = txtfields(24).Text
            adoPrimaryRS("TCSToTValue") = Val(adoPrimaryRS("TCS_AMT")) + Val(adoPrimaryRS("EDUCESS_TCSAMT")) + Val(adoPrimaryRS("HSCESS_TCSAMT"))
            
            adoPrimaryRS!bank = bank
            adoPrimaryRS("hs_cessamt") = txtfields(11).Text
            adoPrimaryRS("Bags_det") = Trim(txtfields(15).Text)
            adoPrimaryRS("tax_code") = Trim(txtTaxCode.Text)
            adoPrimaryRS("Remarks") = Trim(txtfields(20).Text)
            adoPrimaryRS("Roundoff") = Val(txtfields(10).Text)
            adoPrimaryRS("Del_Code") = Trim(txtfields(28).Text)
            adoPrimaryRS("pack_chrg") = Val(txtfields(74).Text)
            adoPrimaryRS("TaxableValue") = Val(txtfields(33).Text)
            
            If CMBRCM.ListIndex > 0 Then
                If CMBRCM.ListIndex = 0 Then
                    adoPrimaryRS("RCM") = "N"
                Else
                    adoPrimaryRS("RCM") = "Y"
                End If
            Else
                adoPrimaryRS("RCM") = "N"
            End If
            
            adoPrimaryRS("IsServiceInvoice") = Left(Combo2.Text, 1)
         
            adoPrimaryRS("Entry_Date") = GetServerDate
            
            adoPrimaryRS("Entry_UserID") = usrid
            
        
            
            adoPrimaryRS("cgstamt") = Val(txtfields(110).Text)
            adoPrimaryRS("sgstamt") = Val(txtfields(109).Text)
            adoPrimaryRS("igstamt") = Val(txtfields(108).Text)
            
            adoPrimaryRS("Total_Quantity") = Val(txtfields(27).Text)
            adoPrimaryRS("podate") = IIf(MaskEdBox1(1).Text = "__/__/____", Null, Format(MaskEdBox1(1).Text, "yyyy-mm-dd"))
            
            
            If Combo1(0).Text = "D-Direct" Then
                adoPrimaryRS("pay_mode") = "D"
            ElseIf Combo1(0).Text = "A-Demand Acceptence" Then
                adoPrimaryRS("pay_mode") = "A"
            ElseIf Combo1(0).Text = "P-Demand Payment" Then
                adoPrimaryRS("pay_mode") = "P"
            End If
            If chk_duty.value = 1 Then
                adoPrimaryRS!LESS_DUTY = "Y"
            Else
                adoPrimaryRS!LESS_DUTY = "N"
            End If
            
            If ADOSECONDARYRS.RecordCount > 0 Then
            
                ADOSECONDARYRS.MoveFirst
                While Not ADOSECONDARYRS.EOF
                    sd = IIf(IsNull(ADOSECONDARYRS(3)), "", ADOSECONDARYRS(3))
                    If sd = "" Or ADOSECONDARYRS(4).value = 0 Or ADOSECONDARYRS(5).value = 0 Then
                        ADOSECONDARYRS.Delete
                    Else
                        ADOSECONDARYRS.MoveNext
                    End If
                Wend
            
            End If
            
            If ADOSECONDARYRS.RecordCount > 0 Then
                SLNO = 0
                Call INVCALC
                ADOSECONDARYRS.MoveFirst
                Do While Not ADOSECONDARYRS.EOF
                    'sd = IIf(IsNull(adoSecondaryRS(3)), "", adoSecondaryRS(3))
                    'If sd = "" Or adoSecondaryRS(4).value = 0 Or adoSecondaryRS(5).value = 0 Then
                     '   adoSecondaryRS.Delete
                    'Else
                        SLNO = SLNO + 1
                        ADOSECONDARYRS(0).value = Divcode
                        ADOSECONDARYRS(1).value = Trim(txtfields(1).Text)
                        ADOSECONDARYRS(2).value = grdDataGrid.Columns(2).Text
                        ADOSECONDARYRS(3).value = grdDataGrid.Columns(3).Text
                        ADOSECONDARYRS(4).value = Val(grdDataGrid.Columns(4).Text & "")
                        ADOSECONDARYRS(5).value = Val(grdDataGrid.Columns(5).Text & "")
                        ADOSECONDARYRS(6).value = Val(grdDataGrid.Columns(6).Text & "")
                        ADOSECONDARYRS(7).value = Val(grdDataGrid.Columns(7).Text & "")
                        ADOSECONDARYRS(8).value = Val(grdDataGrid.Columns(8).Text & "")
                        ADOSECONDARYRS(9).value = Val(grdDataGrid.Columns(9).Text & "")
                        ADOSECONDARYRS(10).value = Val(grdDataGrid.Columns(10).Text & "")
                        ADOSECONDARYRS(11).value = Val(grdDataGrid.Columns(11).Text & "")
                        ADOSECONDARYRS(12).value = Val(grdDataGrid.Columns(12).Text & "")
                        ADOSECONDARYRS(13).value = Val(grdDataGrid.Columns(13).Text & "")
                        ADOSECONDARYRS(14).value = Val(grdDataGrid.Columns(14).Text & "")
                        ADOSECONDARYRS(15).value = Val(grdDataGrid.Columns(15).Text & "")
                        ADOSECONDARYRS(16).value = Val(grdDataGrid.Columns(16).Text & "")
                        ADOSECONDARYRS(17).value = Val(grdDataGrid.Columns(17).Text & "")
                        ADOSECONDARYRS(18).value = Val(grdDataGrid.Columns(18).Text & "")
                        ADOSECONDARYRS(19).value = Val(grdDataGrid.Columns(19).Text & "")
                        ADOSECONDARYRS(20).value = SLNO
                        ADOSECONDARYRS!EDU_CESSPER = Val(grdDataGrid.Columns(21).Text & "")
                        ADOSECONDARYRS!edu_cessamt = Val(grdDataGrid.Columns(22).Text & "")
                        ADOSECONDARYRS!CESS_PER = Val(grdDataGrid.Columns(23).Text & "")
                        ADOSECONDARYRS!cess_amt = Val(grdDataGrid.Columns(24).Text & "")
                        ADOSECONDARYRS("inv_type") = txtfields(5).Text
                        ADOSECONDARYRS("Others") = Val(grdDataGrid.Columns(26).Text & "") 'TXTFIELDS(46).Text
                        ADOSECONDARYRS("HS_CESSPER") = Val(grdDataGrid.Columns(27).Text & "")
                        ADOSECONDARYRS("HS_CESSAMT") = Val(grdDataGrid.Columns(28).Text & "")
                        ADOSECONDARYRS("TCS_PER") = Val(grdDataGrid.Columns(29).Text & "")
                        ADOSECONDARYRS("TCS_AMT") = Val(grdDataGrid.Columns(30).Text & "")
                        ADOSECONDARYRS("EDUCESS_TCSPER") = Val(grdDataGrid.Columns(31).Text & "")
                        ADOSECONDARYRS("EDUCESS_TCSAMT") = Val(grdDataGrid.Columns(32).Text & "")
                        ADOSECONDARYRS("HSCESS_TCSPER") = Val(grdDataGrid.Columns(33).Text & "")
                        ADOSECONDARYRS("HSCESS_TCSAMT") = Val(grdDataGrid.Columns(34).Text & "")
                        
                        
                        ADOSECONDARYRS("HSN Code") = Trim(grdDataGrid.Columns("HSN Code").Text & "")
                        ADOSECONDARYRS("IGST Amt") = Val(grdDataGrid.Columns("IGST Amt").Text & "")
                        ADOSECONDARYRS("SGST Amt") = Val(grdDataGrid.Columns("SGST Amt").Text & "")
                        ADOSECONDARYRS("CGST Amt") = Val(grdDataGrid.Columns("CGST Amt").Text & "")
                        ADOSECONDARYRS("IGST %") = Val(grdDataGrid.Columns("IGST %").Text & "")
                        ADOSECONDARYRS("SGST %") = Val(grdDataGrid.Columns("SGST %").Text & "")
                        ADOSECONDARYRS("CGST %") = Val(grdDataGrid.Columns("CGST %").Text & "")
                        ADOSECONDARYRS("PackChrg_Amt") = Val(grdDataGrid.Columns("Packing Charges Amt").Text & "")
                        ADOSECONDARYRS("TaxableValue") = Val(grdDataGrid.Columns("TaxableValue").Text & "")
                        
                    'End If
                    ADOSECONDARYRS.MoveNext
                Loop
            End If
            
            ADOSECONDARYRS.MoveFirst
            Do While Not ADOSECONDARYRS.EOF
                sd = IIf(IsNull(ADOSECONDARYRS(3)), "", ADOSECONDARYRS(3))
                If sd = "" Then
                    ADOSECONDARYRS.Delete
                End If
                ADOSECONDARYRS.MoveNext
            Loop
            DB.BeginTrans
            adoPrimaryRS.UpdateBatch adAffectAllChapters
            ADOSECONDARYRS.UpdateBatch adAffectAllChapters
            
            ''ig_doccontrol
            DocNoGrp = 0
            CEXNOGRP = 0
            divgrp = ""
            Set rsg = New Recordset
            rsg.Open "SELECT isnull(DocNoGrp,0)""DocNoGrp"",isnull(CexNoGrp,0)""CexNoGrp"",ISNULL(DIVGRP,'')DIVGRP from ig_doccontrol where DOC_REF='" & txtfields(5).Text & "' AND  doc_type='I' and divcode = '" & Divcode & "' AND YEAR_NO='" & YearNo & "'", DB, adOpenStatic
            If rsg.RecordCount > 0 Then
                DocNoGrp = rsg("DOCNOGRP")
                CEXNOGRP = rsg("CexNoGrp")
                divgrp = rsg("DIVGRP")
            End If
            
            Set RSGLB = New Recordset
            RSGLB.Open "SELECT ISNULL(DIVGRP_NOGEN_FLG,'N')DIVGRP FROM IG_PARAM WHERE  DIVCODE='" & Divcode & "'", DB, adOpenStatic
            
            Set Rs = New Recordset
'            Rs.Open "SELECT last_no FROM ig_doccontrol " & _
'             "WHERE divcode='" & divcode & "' AND year_no='" & YearNo & "' " & _
'             "AND DOCNOGRP=" & DocNoGrp & " AND DOC_TYPE='I' AND divGRP='" & divgrp & "'", DB, adOpenStatic, adLockReadOnly
'
'            If Not Rs.EOF Then
'               If txtfields(1).Text = Rs!last_no Then
                  If RSGLB("DIVGRP") = "Y" Then
                     DB.Execute "update ig_doccontrol set Cex_lastno =" & CDbl(Mid$(txtfields(8).Text, 3, 6)) & " where divGRP='" & divgrp & "' AND  divcode='" & Divcode & "'  and year_no='" & YearNo & "' AND CexNoGRP=" & CEXNOGRP & "  AND DOC_TYPE='I'", a
                  Else
                     DB.Execute "update ig_doccontrol set Cex_lastno =" & CDbl(Mid$(txtfields(8).Text, 3, 6)) & " where  divcode='" & Divcode & "' and year_no='" & YearNo & "' AND CexNoGRP=" & CEXNOGRP & "  AND DOC_TYPE='I' and divGRP='" & divgrp & "' " ', a  '' DOC_REF='" & txtfields(5).Text & "' AND
                  End If
                  DB.Execute "update ig_doccontrol set last_no =" & Val(Mid$(txtfields(1).Text, 3, 6)) & " where   divcode='" & Divcode & "' and year_no='" & YearNo & "' AND DOCNOGRP=" & DocNoGrp & "  AND DOC_TYPE='I'  and divGRP='" & divgrp & "'" ', a   ''DOC_REF='" & txtfields(5).Text & "' AND
                                          
                   
                  DB.CommitTrans
               'Else
               '   MsgBox "Deletion Not allowed", vbInformation, head
               'End If
            'End If
          '04/07/12
        '======================================================================
            Set RSYpara = New ADODB.Recordset
            RSYpara.Open "Select isnull(FA_TRANSFER,'N')FA_TRANSFER from ig_invtype Where Divcode ='" & Divcode & "' and inv_type='" & Trim(txtfields(5).Text) & "' ", DB
            
           Set FaPara = New ADODB.Recordset
            FaPara.Open "Select isnull(salapp,'N')Purapp from Fa_paraM ", DB
            If FaPara(0) = "Y" And (Opt = "add" Or Opt = "mod") And RSYpara(0) = "Y" Then
            
                topt = Opt
                Opt = ""
                
                frmFa.sTC = getTCRecords(txtfields(5).Text)
                frmFa.sVocno = Val(Right(txtfields(1).Text, 6))
                frmFa.sVocdt = Format(MaskEdBox1(0).Text, "dd/mm/yyyy")
                frmFa.sBillNo = Trim("")
                frmFa.sBillDt = Trim("")
                frmFa.sTrnType = "SA"
                frmFa.Show vbModal
                
                If Not frmFa.bolTally Then
                    Opt = "del"
                    Canflg = "N"
                    DelFlg = "Y"
                        BolAutoDel = True
                    Call BUTTON_Click(9)
                    BolAutoDel = False
                    '=============================
                        'Deleted Data Recoverd
'                        Call InsertDeletedRecords
                    '==================================
                    Exit Sub
                End If
            End If
            '======================================================================
        'Code added on 01-10-2019'
        IPAddress = Winsock1.LocalIP
        iphost = Winsock1.LocalHostName
        DB.Execute " INSERT INTO ig_trans_log_sales (DIVCODE,SDI_TYPE,DOCNO,DOCDT,SLCODE,AGENT_CODE,PRODUCT_CODE,lot,mix,PACKS,NETT_KGS, " & _
                   " RATE,TAX_CODE,TAXAMT,VALUE,FORM_NAME,MODULE,OPT_MOD,TRACKING_DATE,TRACKING_IPADD,HOSTNAME,USR_ID) " & _
                   " SELECT a.DIVCODE,a.INV_TYPE,a.invono,'" & Format(MaskEdBox1(0).Text, "YYYY-MM-DD") & "','" & txtfields(6).Text & "','" & txtfields(28).Text & "',PROD_CODE,'','',0,qty, " & _
                   " RATE,TAX_CODE,a.TOTALAMT,amount,'INVOICE','SCRAP SALES','INSERTED',GETDATE(),'" & IPAddress & "' ,'" & iphost & "','" & usrid & "' " & _
                   " FROM ig_winvdt a inner join ig_winvhd b on a.divcode=b.divcode and a.invono=b.invono and a.inv_type=b.inv_type WHERE a.invono ='" & txtfields(1).Text & "' and a.INV_TYPE ='" & txtfields(5).Text & "' AND a.DIVCODE='" & Divcode & "' "

            
            MsgBox ("Records Saved Successfully"), vbInformation, head
            
            Set RsInv = New Recordset
            RsInv.Open "exec ksp_scrapsales_invoice_gst '" & Divcode & "','" & txtfields(1).Text & "','" & txtfields(5).Text & "'", DB
            If Not RsInv.EOF Then
                DB.Execute "update ig_winvhd set Invoice_No ='" & RsInv("inv_noPrefix") & "' where divcode ='" & Divcode & "' and INVONO='" & txtfields(1).Text & "' and inv_type='" & txtfields(5).Text & "' "
            End If
            
            Opt = " "
            Call QUERY_MODE
        End If
        
                
        If Opt = "mod" Then
            DB.BeginTrans
            Call INVCALC
            adoPrimaryRS("matl_value") = Val(txtfields(40).Text)
            adoPrimaryRS("bed_amt") = Val(txtfields(43).Text)
            adoPrimaryRS("tax") = Val(txtfields(44).Text)
            adoPrimaryRS("sc_amt") = Val(txtfields(45).Text)
            adoPrimaryRS("totalamt") = Val(txtfields(47).Text)
            adoPrimaryRS("edu_cessamt") = Val(txtfields(0).Text)
            adoPrimaryRS("cess_amt") = Val(txtfields(2).Text)
            adoPrimaryRS("ITamt") = Val(txtfields(3).Text)
            adoPrimaryRS("ITSCamt") = Val(txtfields(4).Text)
            adoPrimaryRS("Others") = txtfields(46).Text
            adoPrimaryRS("HS_CESSAMT") = txtfields(11).Text
            adoPrimaryRS("bags_det") = txtfields(15).Text
            
            adoPrimaryRS("Del_Code") = Trim(txtfields(28).Text)
            
            If chk_duty.value = 1 Then
                adoPrimaryRS!LESS_DUTY = "Y"
            Else
                adoPrimaryRS!LESS_DUTY = "N"
            End If
            
            
            If CMBRCM.ListIndex > 0 Then
            If CMBRCM.ListIndex = 0 Then
                adoPrimaryRS("RCM") = "N"
            Else
                adoPrimaryRS("RCM") = "Y"
            End If
            Else
                adoPrimaryRS("RCM") = "N"
            End If
        
            adoPrimaryRS("IsServiceInvoice") = Left(Combo2.Text, 1)
            
            adoPrimaryRS("cgstamt") = Val(txtfields(110).Text)
            adoPrimaryRS("sgstamt") = Val(txtfields(109).Text)
            adoPrimaryRS("igstamt") = Val(txtfields(108).Text)
            
            
            adoPrimaryRS("tcs_Per") = txtfields(21).Text
            adoPrimaryRS("Educess_tcsPer") = txtfields(22).Text
            adoPrimaryRS("hscess_tcsPer") = txtfields(23).Text
            
            adoPrimaryRS("TCSAssValue") = txtfields(24).Text
            adoPrimaryRS("TCSToTValue") = Val(adoPrimaryRS("TCS_AMT")) + Val(adoPrimaryRS("EDUCESS_TCSAMT")) + Val(adoPrimaryRS("HSCESS_TCSAMT"))


            adoPrimaryRS.UpdateBatch adAffectAllChapters
            ADOSECONDARYRS.UpdateBatch adAffectAllChapters
            DB.CommitTrans
            
            
            
            
        '04/07/12
          '======================================================================
           Set RSYpara = New ADODB.Recordset
            RSYpara.Open "Select isnull(FA_TRANSFER,'N')FA_TRANSFER from ig_invtype Where Divcode ='" & Divcode & "' and inv_type='" & Trim(txtfields(5).Text) & "' ", DB
            
            Set FaPara = New ADODB.Recordset
            FaPara.Open "Select isnull(salapp,'N')Purapp from Fa_paraM ", DB
            If FaPara(0) = "Y" And (Opt = "add" Or Opt = "mod") And RSYpara(0) = "Y" Then
            
                topt = Opt
                Opt = ""
                frmFa.sTC = getTCRecords(txtfields(5).Text)
                frmFa.sVocno = Val(Right(txtfields(1).Text, 6))
                frmFa.sVocdt = Format(MaskEdBox1(0).Text, "dd/mm/yyyy")
                frmFa.sBillNo = Trim("")
                frmFa.sBillDt = Trim("")
                frmFa.sTrnType = "SA"
                frmFa.Show vbModal
                If Not frmFa.bolTally Then
                
                    Opt = "del"
                    Canflg = "N"
                    DelFlg = "Y"
                    BolAutoDel = True
                    Call BUTTON_Click(9)
                    BolAutoDel = False
                    '=============================
                        'Deleted Data Recoverd
'                        Call InsertDeletedRecords
                    '==================================
                    Exit Sub
                End If
            End If
            '======================================================================
            
            
            
            
            MsgBox ("Records Modified Successfully"), vbInformation, head
            Set RsInv = New Recordset
            RsInv.Open "exec ksp_scrapsales_invoice_gst '" & Divcode & "','" & txtfields(1).Text & "','" & txtfields(5).Text & "'", DB
            If Not RsInv.EOF Then
                DB.Execute "update ig_winvhd set Invoice_No ='" & RsInv("inv_noPrefix") & "' where divcode ='" & Divcode & "' and INVONO='" & txtfields(1).Text & "' and inv_type='" & txtfields(5).Text & "' "
            End If
            
            Call BUTTON_Click(10)
            Opt = " "
            Call QUERY_MODE
        End If
        
        If Opt = "del" Then
            Set rsg = New Recordset
            rsg.Open "SELECT isnull(DocNoGrp,0)""DocNoGrp"",isnull(CexNoGrp,0)""CexNoGrp"",ISNULL(DIVGRP,'')DIVGRP from ig_doccontrol where DOC_REF='" & txtfields(5).Text & "' AND  doc_type='I' and divcode = '" & Divcode & "' AND YEAR_NO='" & YearNo & "'", DB, adOpenStatic
            If rsg.RecordCount > 0 Then
                DocNoGrp = rsg("DOCNOGRP")
                CEXNOGRP = rsg("CexNoGrp")
                divgrp = rsg("DIVGRP")
            End If
           Set Rs = New Recordset
           Rs.Open "SELECT isnull(last_no,0)last_no FROM ig_doccontrol " & _
                   "WHERE divcode='" & Divcode & "' AND year_no='" & YearNo & "' " & _
                   "AND DOCNOGRP=" & DocNoGrp & " AND DOC_TYPE='I' AND divGRP='" & divgrp & "'", DB, adOpenStatic, adLockReadOnly
            If Not Rs.EOF Then
               If Val(Right(txtfields(1).Text, 6)) = Rs!last_no Then
               Else
                  MsgBox "Delete not allowed", vbInformation, head
                  Call BUTTON_Click(10)
                  Exit Sub
               End If
            End If
            If DelFlg = "Y" Then
                
                    DB.BeginTrans
                    
                                
                'Code added on 01-10-2019'
                IPAddress = Winsock1.LocalIP
                iphost = Winsock1.LocalHostName
                DB.Execute " INSERT INTO ig_trans_log_sales (DIVCODE,SDI_TYPE,DOCNO,DOCDT,SLCODE,AGENT_CODE,PRODUCT_CODE,lot,mix,PACKS,NETT_KGS, " & _
                           " RATE,TAX_CODE,TAXAMT,VALUE,FORM_NAME,MODULE,OPT_MOD,TRACKING_DATE,TRACKING_IPADD,HOSTNAME,USR_ID) " & _
                           " SELECT a.DIVCODE,a.INV_TYPE,a.invono,'" & Format(MaskEdBox1(0).Text, "YYYY-MM-DD") & "','" & txtfields(6).Text & "','" & txtfields(28).Text & "',PROD_CODE,'','',0,qty, " & _
                           " RATE,TAX_CODE,a.TOTALAMT,amount,'INVOICE','SCRAP SALES','DELETED',GETDATE(),'" & IPAddress & "' ,'" & iphost & "','" & usrid & "' " & _
                           " FROM ig_winvdt a inner join ig_winvhd b on a.divcode=b.divcode and a.invono=b.invono and a.inv_type=b.inv_type WHERE a.invono ='" & txtfields(1).Text & "' and a.INV_TYPE ='" & txtfields(5).Text & "' AND a.DIVCODE='" & Divcode & "' "
        
                    
                    DB.Execute "delete from ig_winvdt where divcode='" & Divcode & "' and invono = '" & txtfields(1).Text & "' and INV_TYPE ='" & txtfields(5).Text & "'"
                    DB.Execute "delete from ig_winvhd where divcode='" & Divcode & "' and invono = '" & txtfields(1).Text & "' and INV_TYPE ='" & txtfields(5).Text & "' and invdt = '" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "'"
                    ''ig_doccontrol
                        CEXNOGRP = 0
                        DocNoGrp = 0
                        divgrp = ""
                        Set rsg = New Recordset
                        rsg.Open "SELECT isnull(DocNoGrp,0)docnogrp,isnull(CexNoGrp,0)cexnogrp,ISNULL(DIVGRP,'')DIVGRP from ig_doccontrol where DOC_REF='" & txtfields(5).Text & "' AND  doc_type='I' and divcode = '" & Divcode & "' and year_no='" & YearNo & "'", DB, adOpenStatic
                        If rsg.RecordCount > 0 Then
                            DocNoGrp = rsg("DOCNOGRP")
                            CEXNOGRP = rsg("cexNogrp")
                            divgrp = rsg("DIVGRP")
                        End If
                        
                        Set RSGLB = New Recordset
                        RSGLB.Open "SELECT ISNULL(DIVGRP_NOGEN_FLG,'N')DIVGRP FROM IG_PARAM WHERE  DIVCODE='" & Divcode & "'", DB, adOpenStatic
                
                        Set rsg = New Recordset
                        rsg.Open "select ISNULL(max(LAST_NO),0)  from ig_doccontrol where divcode='" & Divcode & "' and year_no='" & YearNo & "' and doc_type='I' AND DOCNOGRP=" & DocNoGrp & " and DIVGRP ='" & divgrp & "' ", DB, adOpenStatic
                        
                        If rsg(0) = Val(Right(txtfields(1).Text, 6)) Then
                            DB.Execute "UPDATE IG_DOCCONTROL SET LAST_NO=last_no-1 WHERE divcode='" & Divcode & "' and DOC_TYPE='I' AND DOCNOGRP=" & DocNoGrp & " and year_no='" & YearNo & " and DIVGRP ='" & divgrp & "' '"
                        End If
                        
                        Set rsg = New Recordset
                        If RSGLB("DIVGRP") = "Y" Then
                            rsg.Open "select isnull(cex_lastno,1) from ig_doccontrol where divGRP='" & divgrp & "' and year_no='" & YearNo & "' and doc_type='I' AND cexNOGRP=" & CEXNOGRP & "", DB, adOpenStatic
                            
                            If rsg(0) = Val(Right(txtfields(8).Text, 6)) Then
                                DB.Execute "UPDATE IG_DOCCONTROL SET cex_LASTNO=cex_lastno-1 WHERE divgrp='" & divgrp & "' AND  divcode='" & Divcode & "' and DOC_TYPE='I' AND CexNOGRP=" & CEXNOGRP & " and year_no='" & YearNo & "'"
                            End If
                        Else
                            rsg.Open "select isnull(cex_lastno,1) from ig_doccontrol where divcode='" & Divcode & "' and year_no='" & YearNo & "' and doc_type='I' AND cexNOGRP=" & CEXNOGRP & "", DB, adOpenStatic
                            
                            If rsg(0) = Val(Right(txtfields(8).Text, 6)) Then
                                DB.Execute "UPDATE IG_DOCCONTROL SET cex_LASTNO=cex_lastno-1 WHERE divcode='" & Divcode & "' and DOC_TYPE='I' AND CexNOGRP=" & CEXNOGRP & " and year_no='" & YearNo & "'"
                            End If
                        End If
                    DB.CommitTrans
                    MsgBox ("Records Deleted Successfully"), vbInformation, head
               
               ElseIf Canflg = "Y" Then
                DB.BeginTrans
                    
                    DB.Execute "Update IG_WINVHD set Cancelled='Y',Cancel_dt=getdate(),Can_Remarks='" & Trim(Text1.Text) & "' where divcode='" & Divcode & "'and inv_type = '" & txtfields(5).Text & "'  and invono = '" & txtfields(1).Text & "' and invdt = '" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "'"
                
                'Code added on 01-10-2019'
                IPAddress = Winsock1.LocalIP
                iphost = Winsock1.LocalHostName
                DB.Execute " INSERT INTO ig_trans_log_sales (DIVCODE,SDI_TYPE,DOCNO,DOCDT,SLCODE,PRODUCT_CODE,lot,mix,PACKS,NETT_KGS, " & _
                           " RATE,TAX_CODE,TAXAMT,VALUE,FORM_NAME,MODULE,OPT_MOD,TRACKING_DATE,TRACKING_IPADD,HOSTNAME,USR_ID) " & _
                           " SELECT a.DIVCODE,a.INV_TYPE,a.invono,'" & Format(MaskEdBox1(0).Text, "YYYY-MM-DD") & "','" & txtfields(6).Text & "',PROD_CODE,'','',0,qty, " & _
                           " RATE,TAX_CODE,a.TOTALAMT,amount,'INVOICE','SCRAP SALES','CANCEL',GETDATE(),'" & IPAddress & "' ,'" & iphost & "','" & usrid & "' " & _
                           " FROM ig_winvdt a inner join ig_winvhd b on a.divcode=b.divcode and a.invono=b.invono and a.inv_type=b.inv_type WHERE a.invono ='" & txtfields(1).Text & "' and a.INV_TYPE ='" & txtfields(5).Text & "' AND a.DIVCODE='" & Divcode & "' "
        
        
                DB.CommitTrans
                    MsgBox ("Invoice Cancelled Successfully"), vbInformation, head
               End If
                    
                    
            Call BUTTON_Click(10)
            Opt = " "
            Call QUERY_MODE
            
             Screen.MousePointer = 0
             
        End If
    Case 10
        Opt = " "
        Call QUERY_MODE
        SSTab1.Tab = 0
        Frame6.Visible = False
    Case 11
        Unload Me
    Case 12
            Screen.MousePointer = 11
            INVOICEPRN.DataCombo2.Text = txtfields(5).Text
            INVOICEPRN.DataCombo1.Text = txtfields(1).Text
            Screen.MousePointer = 0
    Case 13
    
        Set yy = New Recordset
        yy.Open "select totalamt from ig_winvhd where invono='" & txtfields(1).Text & "' and inv_type='" & txtfields(5).Text & "'", DB, adOpenStatic
        If Not yy.EOF Then
            Dim totword As String
            totword = Num_To_Word(Val(yy("totalamt")))
        End If
        
        Set Rs = New Recordset
        Rs.Open "select * from pp_divmas where divcode='" & Divcode & "' ", DB, adOpenStatic
        If Rs.RecordCount > 0 Then
        
            If CustId = "bannari" Then
            
                CrystalReport1.Reset
                CrystalReport1.Connect = connectstring
                CrystalReport1.ReportFileName = Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "Report\ScrapSales\SCrapInvoice.rpt"
                CrystalReport1.Formulas(0) = "divname = '" & Rs(1).value & "'"
                CrystalReport1.Formulas(1) = "F1= '" & Rs(3).value & "'"
                CrystalReport1.Formulas(2) = "F2 = '" & Rs(6).value & "'"
                CrystalReport1.Formulas(3) = "F3 = " & tmp & ""
                CrystalReport1.Formulas(4) = "F4 = " & amt & ""
                CrystalReport1.ParameterFields(0) = "@DIVCODE;" & Divcode
                CrystalReport1.ParameterFields(1) = "@INVNO;" & txtfields(1).Text
                CrystalReport1.ParameterFields(2) = "@INVTYPE;" & txtfields(5).Text
                CrystalReport1.ParameterFields(3) = "totword;" & totword
                CrystalReport1.WindowState = crptMaximized
                CrystalReport1.WindowShowPrintSetupBtn = True
                CrystalReport1.WindowShowPrintBtn = True
                SendKeys "{enter}"
                CrystalReport1.Action = 2
                CrystalReport1.PrinterCopies = 1
           
            Else
                Set DB = New Connection
                DB.Open connectstring
                Dim CryCls_ScrapSales_ScrapInvoice As New clsCrystal
                Set CryCls_ScrapSales_ScrapInvoice.cryRept = Cry_ScrapSales_Invoice 'Cry_ScrapSales_ScrapInvoice
                CryCls_ScrapSales_ScrapInvoice.CrystalPrint
        
                CrystalReport1.Reset
                CrystalReport1.Connect = connectstring
                CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
                
                invtyp = txtfields(5).Text
                invno = txtfields(1).Text
                
                CrystalReport1.ParameterFields(0) = "@DivCode; " & Divcode
                CrystalReport1.ParameterFields(1) = "@INVNO; " & invno
                CrystalReport1.ParameterFields(2) = "@INVTYPE; " & invtyp
                'CrystalReport1.SelectionFormula = "{PO_PRH.PRDATE} = DATE(" & Val(Year(docdt)) & "," & Val(Month(docdt)) & "," & Val(Day(docdt)) & ")  and {PO_PRH.PRNO} >=" & FromPRNO & " and {PO_PRH.PRNO} <=" & ToPRNO & "  and {PO_PRH.DIVCODE}='" & divcode & "'"
                CrystalReport1.WindowShowPrintSetupBtn = True
                CrystalReport1.WindowShowSearchBtn = True
                CrystalReport1.WindowState = crptMaximized
                
                SendKeys "{ENTER}"
                CrystalReport1.Action = 1
                CrystalReport1.PrinterCopies = 1
                Screen.MousePointer = 0
            End If
        End If
        
        
    End Select


Exit Sub
BUTTON_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure BUTTON_Click of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub BUTTON_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)


On Error GoTo BUTTON_KeyDown_Error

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
BUTTON_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure BUTTON_KeyDown of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub cmdCanDelCancel_Click()
    Frame8.Visible = False
    Buttonframe.Enabled = True
End Sub

Private Sub cmdCanDelOk_Click()
On Error GoTo cmdCanDelOk_Click_Error
    Opt = "del"
    If Option2.value = True Then
        Canflg = "Y"
        DelFlg = "N"
        Call CanDelQry
        Buttonframe.Enabled = True
    Else
        Canflg = "N"
        DelFlg = "Y"
        Call CanDelQry
        Buttonframe.Enabled = True
    End If
Exit Sub
cmdCanDelOk_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure cmdCanDelOk_Click of Form Scrap Invoice", vbInformation, head
 
End Sub

Private Sub CmdDSCSignView_Click()
On Error GoTo CmdFrtSUp_Click_Error

   'loop through the items in the ListBox
Dim fso As New FileSystemObject

For i = 0 To List1.ListCount - 1
    If List1.Selected(i) = True Then
        listval = List1.List(i)
        Set Rs = New Recordset
        Rs.Open "exec Ksp_Invoice_DSCSignFile '" & Divcode & "','" & Trim(txtfields(5).Text) & "','" & Trim(txtfields(1).Text) & "','" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "','" & Trim(txtfields(6).Text) & "','" & Trim(listval) & "','SCRAP'", DB, adOpenStatic
        If Not Rs.EOF Then
            If IsNull(Rs(0)) = False Then
                sFilePath = Replace(Rs(0), "\\", "\") ''App.path & "\RMERPPO" & CustId & "\" & Divcode & "-PONO-" & Trim(txtfields(0).Text) + " DT-" + Trim(Format(MaskEdBox3.Text, "dd-mm-yy")) + "-" + Left(Trim(Text1.Text), 15) & ".pdf"
                sFile = sFilePath
                If fso.FileExists(sFilePath) Then
                    ShellExecute 0&, "Print", sFilePath, "", "", vbNormalFocus
                                        
                End If
            End If
        End If
     End If
  Next
  SSTab4.Visible = False
Exit Sub
CmdFrtSUp_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure CmdFrtSUp_Click of Form Invoice", vbInformation, head


End Sub

Private Sub cmdremcancel_Click()
    Frame9.Visible = False
    Buttonframe.Enabled = True
    Call BUTTON_Click(10)
End Sub

Private Sub cmdremok_Click()
On Error GoTo cmdremok_Click_Error

    Buttonframe.Enabled = True
    Frame9.Visible = False
    BUTTON(9).SetFocus
    'Call BUTTON_Click(9)
    Exit Sub

Exit Sub
cmdremok_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure cmdremok_Click of Form Invoice", vbInformation, head

End Sub

Private Sub Command2_Click()
 Dim UserName As String
 Dim r As Long
 
    UserName = ""
    If usrid <> "" Then
        webuser = Trim(usrid)
    Else
        webuser = ""
    End If
    
    Set RSnew = New Recordset
    RSnew.Open "select dbo.decryptstring(password) password,user_name from pp_passwd where DIVCODE='" & Divcode & "' AND module='" & ModuleNo & "' and USER_ID='" & webuser & "'", DB, adOpenStatic
    
    If RSnew.RecordCount > 0 Then
        Webpasswd = Trim(RSnew("password"))
        UserName = Trim(RSnew("user_name"))
    Else
        webpath = ""
    End If
    
    Set RSnew = New Recordset
    RSnew.Open "select ISNULL(EInvoice_URL,'')EInvoice_URL from IG_WPARAM WHERE DIVCODE='" & Divcode & "'", DB, adOpenStatic
    
    If RSnew.RecordCount > 0 Then
        webpath = Trim(RSnew("EInvoice_URL"))
    Else
        webpath = ""
    End If
    
    Token = 0
    Set RsEInv = New Recordset
    RsEInv.Open "EXEC ksp_UserSessionInsert '" & Divcode & "','" & ModuleNo & "','" & usrid & "','" & UserName & "','" & Format(pdate, "yyyy-MM-dd") & "','" & LocalIPAdd & "','" & LocalHost & "','" & GSTRDBNAME & "'", DB
    If Not RsEInv.EOF Then
        Token = RsEInv(0)
    Else
        MsgBox "Please Create user rights", vbInformation
        Exit Sub
    End If
 
    r = ShellExecute(0, "open", "" & webpath & "?TokenId=" & Token & " ", 0, 0, 1)
 
End Sub

Private Sub Command3_Click()
On Error Resume Next

Dim wdismeter As Double
Dim tbale As Double, grosswt As Double

  
wdismeter = 0
    rfooter = ""
    a = 0
    B = List1.ListCount
    List1.ListIndex = 0
    
    Dim bol1 As Boolean
    bol1 = False

    i = 0
    
     'Code added on  24.12.2020
    Set rsinnew = New Recordset
    rsinnew.Open "select isnull(Qrcode,'') Qrcode ,isnull(sno,0) sno from ig_Weinvoice where  divcode='" & Divcode & "' and  isnull(irn_no,'')<>''  AND INV_NO='" & txtfields(1).Text & "' AND INV_TYPE='" & txtfields(5).Text & "' AND convert(date,date)='" & Format(MaskEdBox1(0), "yyyy-mm-dd") & "'", DB, adOpenStatic
    If rsinnew.RecordCount > 0 Then
      strfile = rsinnew(0)
      Sno = rsinnew(1)
    Else
        strfile = ""
        Sno = 0
    End If
    
     GenerateBMP StrPtr("c:\SignQR.bmp"), StrPtr(strfile), 1.2, 1.2, QualityLow

        Set rsIn = New Recordset
        rsIn.Open "select Qrcode from ig_Weinvoice where  divcode='" & Divcode & "' and sno='" & Sno & "' AND INV_NO='" & Trim(txtfields(1).Text) & "' and  isnull(irn_no,'')<>'' AND  INV_TYPE='" & Trim(txtfields(5).Text) & "' AND convert(date,date)='" & Format(MaskEdBox1(0), "yyyy-mm-dd") & "' ", DB, adOpenStatic
        If rsIn.EOF = True Then
        End If

            Dim binObj As ADODB.Stream
                Sql = "SELECT  * FROM ig_Weinvoice WHERE divcode='" & Divcode & "' and sno='" & Sno & "' and INV_NO='" & Val(txtfields(1).Text) & "' and  isnull(irn_no,'')<>'' AND INV_TYPE='" & Trim(txtfields(5).Text) & "' AND convert(date,date)='" & Format(MaskEdBox1(0), "yyyy-mm-dd") & "' "
                Set RSnew = New Recordset
                RSnew.Open Sql, DB, adOpenKeyset, adLockOptimistic
                If Not (RSnew.BOF And RSnew.EOF) Then
                         Set binObj = New ADODB.Stream
                         binObj.Type = adTypeBinary
                         binObj.Open
                         binObj.LoadFromFile "c:\SignQR.bmp"
                         RSnew!QrcodeImg = binObj.Read
                         RSnew.Update
                         binObj.Close
                         Set binObj = Nothing
                 End If
 'Code added on  24.12.2020
    
    
    ' 23-03-2018 Print Type 'Annamalai.S
    DB.CommandTimeout = 1000
    DB.Execute " set arithabort on "
    DB.Execute "ksp_TableExists TEMP_SSALESPRINTTYPE"
    DB.Execute "CREATE TABLE TEMP_SSALESPRINTTYPE (INV_NO [varchar](12) NULL,INV_TYPE [varchar](4) NULL, ipad [varchar](6),Divcode varchar(3),invsno numeric(4),PRINTHEAD VARCHAR(30))"
    
    
    Do While Not a = B
        If List1.Selected(List1.ListIndex) = True Then
'            If bol1 Then
'                MsgBox "Select any one type", vbInformation, head
'                Exit Sub
'            End If
        bol1 = True
'            If rfooter = "" Then
                rfooter = "'" & List1.List(List1.ListIndex) & "'"
          DB.Execute "INSERT INTO TEMP_SSALESPRINTTYPE  (INV_NO ,INV_TYPE , ipad ,Divcode,invsno,PRINTHEAD ) VALUES('" & txtfields(1).Text & "','" & txtfields(5).Text & "','" & TLocalIPAdd & "','" & Divcode & "','" & (a + 1) & "'," & rfooter & ")"
    
        End If
        If Not B - 1 = List1.ListIndex Then List1.ListIndex = List1.ListIndex + 1
        a = a + 1
        i = i + 1
    Loop
    
        If UCase(CustId) <> "ASM" And UCase(CustId) <> "SKS" Then
            Dim clsCryRpt As New clsCrystal
            
            If UCase(CustId) = "SARANYA" Then
                Set clsCryRpt.cryRept = Cry_SSales_Invoice_Ashoktex 'Cry_SSalesInvoice '''14.12.21 changed Cry_saranya_scrap_invoice_gst_new 'Cry_saranya_scrap_invoice_gst
            ElseIf UCase(CustId = "ASM") Then
                Set clsCryRpt.cryRept = Cry_scrapinvoice_GST
            ElseIf UCase(CustId) = "KALSOFTE" Then
                Set clsCryRpt.cryRept = Cry_kalpatharu_invoice ' kalpatharu software Ltd
            ElseIf UCase(CustId = "COTTON") And UCase(CustId1) = "SRG" Then
                Set clsCryRpt.cryRept = Cry_SRG_SInv_print
            ElseIf UCase(CustId = "SJS") Then
                Set clsCryRpt.cryRept = Cry_Scrap_Inv
            ElseIf UCase(CustId = "SKS") Then
                Set clsCryRpt.cryRept = Cry_SSales_Invoice_SKS 'Cry_ScrapInv_SKS
            ElseIf UCase(CustId = "CHERAN") Then
                Set clsCryRpt.cryRept = Cry_SSales_Invoice_Cheran
            ElseIf UCase(CustId = "COTTON") And UCase(CustId1) = "SCMSPIN" Then
                Set clsCryRpt.cryRept = Cry_SSales_Invoice_SCMUnit1
            ElseIf UCase(CustId = "COTTON") Then
                Set clsCryRpt.cryRept = Cry_ScrapInv_SCMTS
            ElseIf UCase(CustId = "JTCL") Or UCase(CustId = "SKY") Then
                Set clsCryRpt.cryRept = Cry_scrapinvoice_JTCLSKY
            ElseIf UCase(CustId) = "KUMARAGIRI" Then
                If Trim(txtfields(5).Text) = "SC" Then
                    Set clsCryRpt.cryRept = Cry_ScrapSalesInvoicePrint_Kum_SC
                Else
                    Set RsInv = New Recordset
                    RsInv.Open "select isnull(fa_transfer,'N') Fa from ig_invtype where divcode='" & Divcode & "'  and inv_type='" & Trim(txtfields(5).Text) & "'", DB
                    If Not RsInv.EOF Then
                        If RsInv(0) = "N" Then
                            Set clsCryRpt.cryRept = Cry_SSales_DC
                        Else
                            Set clsCryRpt.cryRept = Cry_Kum_SSales_Invoice
                        End If
                    End If
                End If
            ElseIf UCase(CustId) = "JAT" Then
            
                Set clsCryRpt.cryRept = Cry_ScrapSales_Invoice_JAT
           ElseIf UCase(CustId) = "SSVDB" Then
                Set clsCryRpt.cryRept = Cry_ScrapInvoice_SSVDB
            ElseIf UCase(CustId) = "ROHITH" Then
                Set clsCryRpt.cryRept = Cry_SSalesInvoice_Rohith 'Cry_SSales_Invoice_Rohith 'Cry_ScrapSalesInvoice_Rohith
            ElseIf UCase(CustId) = "KARTYA" Then
                Set clsCryRpt.cryRept = Cry_ScrapInvoice_Kartya
            Else
                Set clsCryRpt.cryRept = Cry_scrapinvoice_GST_old
            End If
                           
          clsCryRpt.CrystalPrint
          CrystalReport1.Reset
          CrystalReport1.Connect = connectstring
          CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
    
          CrystalReport1.ParameterFields(0) = "@DIVCODE;" & Divcode & ""
          CrystalReport1.ParameterFields(1) = "@INV_NO;" & txtfields(1) & ""
          CrystalReport1.ParameterFields(2) = "@INV_TYPE;" & txtfields(5) & ""
          
          If (UCase(CustId) = "ROHITH" Or UCase(CustId) = "KARTYA") Then
            CrystalReport1.ParameterFields(3) = "@IpAdd;" & TLocalIPAdd & ""
          End If
          
          CrystalReport1.Formulas(0) = "invHead=" & Trim(rfooter) & ""
          
          CrystalReport1.WindowShowPrintSetupBtn = True
          CrystalReport1.WindowShowSearchBtn = True
          CrystalReport1.WindowState = crptMaximized
          SendKeys "{ENTER}"
          SendKeys "{ENTER}"
          CrystalReport1.Action = 1
          CrystalReport1.PrinterCopies = 1
          Screen.MousePointer = 0
  End If
'            Else
'                rfooter = rfooter & ",'" & List1.list(List1.ListIndex) & "'"
'            End If

''        End If
''        If Not B - 1 = List1.ListIndex Then List1.ListIndex = List1.ListIndex + 1
''        a = a + 1
''        I = I + 1
''    Loop

 If UCase(CustId) = "ASM" Or UCase(CustId) = "SKS" Then
                Dim Crycls_Invoice_GST1 As New clsCrystal
                
                If UCase(CustId = "SKS") Then
                    Set Crycls_Invoice_GST1.cryRept = Cry_Scrap_Sales_Invoice_SKS 'Cry_ScrapSalesInvoice_SKS
                Else
                    Set Crycls_Invoice_GST1.cryRept = Cry_Gst_Invoice_OverAll_Print
                End If
                
                
                Crycls_Invoice_GST1.CrystalPrint
                CrystalReport1.Reset
                CrystalReport1.Connect = connectstring
                CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
                DOCDT = Format(MaskEdBox1(0).Text, "yyyy-MM-dd")
                CrystalReport1.ParameterFields(0) = "@DIVCODE ;" & Divcode
                CrystalReport1.ParameterFields(1) = "@INV_NO ;" & txtfields(1).Text
                CrystalReport1.ParameterFields(2) = "@INV_TYPE  ;" & txtfields(5).Text
                CrystalReport1.ParameterFields(3) = "@TempTable  ;" & TLocalIPAdd
                'CrystalReport1.Formulas(0) = "QrImg='" & "C:\SignQR.bmp" & "'"
                'CrystalReport1.Formulas(1) = "Bags='" & Trim(pack_no) & "'"
                CrystalReport1.WindowShowPrintSetupBtn = True
                CrystalReport1.WindowShowSearchBtn = True
                CrystalReport1.WindowState = crptMaximized
                
                SendKeys "{ENTER}"
                CrystalReport1.Action = 1
                CrystalReport1.PrinterCopies = 1
                Screen.MousePointer = 0
    End If
    SSTab4.Visible = False
    Exit Sub



    
End Sub

Private Sub DTPicker1_CloseUp(Index As Integer)
On Error GoTo DTPicker1_CloseUp_Error

Select Case Index
        Case 0
            MaskEdBox1(0).Text = DTPicker1(0).value
        Case 2
            MaskEdBox1(2).Text = DTPicker1(2).value
        Case 3
            MaskEdBox1(3).Text = DTPicker1(3).value
    End Select


Exit Sub
DTPicker1_CloseUp_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure DTPicker1_CloseUp of Form ScrapInvoice", vbInformation, head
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
   MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_KeyDown of Form Lab_load_unload", vbInformation, head
End Sub

    Private Sub Form_Load()
On Error GoTo Form_Load_Error
    CustLen = 7
    Opt = "qry"
    B = 0
    Set DB = New Connection
    DB.CursorLocation = adUseClient
    DB.Open "PROVIDER=MSDataShape;" & connectstring
    'db.Open connectstring
    desc.Caption = "Query"
    
    If UCase(CustId) = "COTTON" Then
        heading.Caption = "Scrap / Spares Invoice"
    Else
        heading.Caption = "Scrap Invoice"
    End If
    
    DATLAB.Caption = Date
    stbar.Panels(1).Text = head
    txtfields(47).FontBold = True
    DTPicker1(0).value = pdate
    'DTPicker1(1).Value = pdate
    DTPicker1(2).value = pdate
    grdDataGrid.HeadLines = 2.5
    Call QUERY_MODE
    SSTab1.Tab = 0
    If UCase(CustId) = "KALSOFTE" Then
        Label4.Caption = "Po No"
        MaskEdBox1(1).Visible = True
        DTPicker1(1).Visible = True
        Label5.Visible = True
    End If
    Call getCusttype
     
    Set rsmail = New Recordset
    rsmail.Open "select isnull(EInvoice_Btn,'N')EInvoice_Btn from IG_WPARAM where divcode='" & Divcode & "' ", DB, adOpenStatic, adLockBatchOptimistic
 
    If rsmail("EInvoice_Btn") = "Y" Then
        Command2.Visible = True
    Else
        Command2.Visible = False
    End If
     
     
    BUTTON(0).ToolTipText = "Add (Ctrl A)"
    BUTTON(1).ToolTipText = "Modify (Ctrl M)"
    BUTTON(2).ToolTipText = "Delete (Ctrl D)"
    'BUTTON(3).ToolTipText = "List (Ctrl L)"
    BUTTON(4).ToolTipText = "Find (Ctrl F)"
    BUTTON(5).ToolTipText = "First Record (Ctrl Left)"
    BUTTON(6).ToolTipText = "Next Record (Ctrl Down)"
    BUTTON(7).ToolTipText = "Previous Record (Ctrl Up)"
    BUTTON(8).ToolTipText = "Last Record (Ctrl Right)"
    BUTTON(9).ToolTipText = "Save (Ctrl S)"
    BUTTON(10).ToolTipText = "Cancel (Ctrl BackSpace)"
    BUTTON(11).ToolTipText = "Exit (Ctrl Q)"
    BUTTON(12).ToolTipText = "Print (Ctrl P)"
    BUTTON(13).ToolTipText = "Crystal (Ctrl Y)"

    grdDataGrid.ScrollBars = dbgBoth
Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form ScrapInvoice", vbInformation, head
End Sub

Public Sub QUERY_MODE()
On Error GoTo query_mode_Error

    If Opt = " " Or Opt = "qry" Then
        desc.Caption = "Query"
         Set adoPrimaryRS = New Recordset
     adoPrimaryRS.Open "SHAPE {select divcode,invono,invdt,party_code,party_name,pay_mode,del_date,credit_day,bank,carr_code,lr_number,lrdate,cons_add1,cons_add2,cons_add3,cons_add4,prep_time,rem_time,matl_value,bed_amt,aed_amt,tax,sc_amt,totalamt,vehicleno,EDU_CESSAMT,less_duty,cess_amt,ITAMT,ITSCAMT,DESPATCH_TO,inv_type,cex_inv_type,cex_inv_no,roundoff,Others,HS_CESSAMT,BAGS_DET,tax_code,TCS_AMT,EDUCESS_TCSAMT,HSCESS_TCSAMT,Remarks,CGSTAMT,SGSTAMT,IGSTAMT,RCM,podate,Total_Quantity,IsServiceInvoice,Del_Code,pack_chrg,TaxableValue from ig_winvhd where divcode='" & Divcode & "' and invdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "'  order by invono} AS ParentCMD APPEND " & _
                "({select divcode,invono,prod_code,prod_desc,Rate,qty,amount,bed_per,bed_amt,aed_per,aed_amt,st_per,st_amt,sc_per,sc_amt,IT_PER,IT_AMT,ITSC_PER,ITSC_AMT,totalamt,INVSNO,EDU_CESSPER,EDU_CESSAMT,Cess_per,Cess_amt,inv_type,Others,HS_CESSPER,HS_CESSAMT,TCS_PER,TCS_AMT,EDUCESS_TCSPER,EDUCESS_TCSAMT,HSCESS_TCSPER,HSCESS_TCSAMT,HSN ""HSN Code"",CGSTPER ""CGST %"",CGSTAMT ""CGST Amt"",SGSTPER ""SGST %"",SGSTAMT ""SGST Amt"",IGSTPER ""IGST %"",IGSTAMT ""IGST Amt"",PackChrg_Amt,TaxableValue,GST_ID from ig_winvdt where divcode='" & Divcode & "' order by invono} AS ChildCMD  RELATE 'DIVCODE' TO 'DIVCODE','invono' TO 'invono','inv_type' TO 'inv_type') AS ChildCMD ", DB, adOpenStatic, adLockBatchOptimistic
            If adoPrimaryRS.RecordCount > 0 Then
        Else
            MsgBox ("No Records Found"), vbInformation, head
            txtfields(40).Text = "" 'ass.value
            txtfields(43).Text = "" 'bed
            txtfields(45).Text = "" 'tax
            txtfields(46).Text = "" 'surcharge
            txtfields(47).Text = "" 'Invoice
            txtfields(0).Text = "" 'EDU CESS
            Set grdDataGrid.DataSource = Nothing
            'Call NEWFORM(BUTTON, 1)
            Call NEWFORM(BUTTON, GSNO)
            Exit Sub
        End If
        If adoPrimaryRS.RecordCount > 0 Then
            adoPrimaryRS.MoveLast
            Set ADOSECONDARYRS = New Recordset
            Set ADOSECONDARYRS.DataSource = adoPrimaryRS("ChildCMD").UnderlyingValue
            If ADOSECONDARYRS.RecordCount > 0 Then
                Set grdDataGrid.DataSource = ADOSECONDARYRS.DataSource
                Call gridalign
            End If
            Call ENABLCONTLS
            
            'Call NEWFORM(BUTTON, 1)
            Call NEWFORM(BUTTON, GSNO)
            Call disablcontls
            grdDataGrid.AllowAddNew = False
            grdDataGrid.AllowUpdate = False
        End If
        Call bindcontls
    End If


Exit Sub
query_mode_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure query_mode of Form ScrapInvoice", vbInformation, head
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
    txtfields(15).Locked = False


Exit Sub
disablcontls_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure disablcontls of Form ScrapInvoice", vbInformation, head
End Sub
Public Sub ENABLCONTLS()
    Dim c As Control
On Error GoTo ENABLCONTLS_Error

    For Each c In Me.Controls
     If TypeOf c Is TextBox Or TypeOf c Is ComboBox Then c.Locked = False
    Next
    'For i = 6 To 28
    'txtFields(i).Locked = True
    'Next
    txtfields(30).Locked = False
    txtfields(5).Locked = True
    Set yy = New Recordset
    yy.Open " select invnoedit from ig_wparam where divcode='" & Divcode & "'", DB
    If Not yy.EOF Then
    If IsNull(yy(0)) = False And yy(0) = "N" Then
        txtfields(1).Locked = True
    Else
        txtfields(1).Locked = False
    End If
    End If
    txtfields(9).Locked = True
    txtfields(8).Locked = True


Exit Sub
ENABLCONTLS_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ENABLCONTLS of Form ScrapInvoice", vbInformation, head
End Sub


Public Sub gridalign()
    On Error Resume Next
    grdDataGrid.Columns("IGST Amt").NumberFormat = "#####0.00"
    grdDataGrid.Columns("SGST Amt").NumberFormat = "#####0.00"
    grdDataGrid.Columns("CGST Amt").NumberFormat = "#####0.00"
    grdDataGrid.Columns("IGST %").NumberFormat = "#####0.00"
    grdDataGrid.Columns("SGST %").NumberFormat = "#####0.00"
    grdDataGrid.Columns("CGST %").NumberFormat = "#####0.00"
    
With grdDataGrid
i = 0
'    Do While i < 34
'    If i <> 4 And i <> 5 Then
'    .Columns(i).Locked = True
'    End If
'    i = i + 1
'    Loop
    .Columns(0).Width = 0
    .Columns(0).Visible = False
    .Columns(1).Visible = False
    .Columns(2).Visible = False
    .Columns(9).Visible = False
    .Columns(10).Visible = False
    .Columns(25).Visible = False
    .Columns(20).Locked = True
    .Columns(35).Locked = True
    If UCase(CustId) = "COTTON" Then 'Added on 09-07-2018 for SCM  (for Spare sales)'
        .Columns(3).Caption = "Scrap / Spares Name"
    Else
        .Columns(3).Caption = "Scrap Name"
    End If
    .Columns(3).Locked = True
    .Columns(3).Width = 2500
    
    .Columns(4).Caption = "       Rate"
    .Columns(4).Width = 1100  'rate
    .Columns(4).NumberFormat = "#0.0000"
    .Columns(4).Alignment = dbgRight
    
    .Columns(5).Caption = "             Qty"
    .Columns(5).Width = 1000  'qty
    .Columns(5).NumberFormat = "#0.000"
    .Columns(5).Alignment = dbgRight
    
    .Columns(6).Caption = "     Value"
    .Columns(6).Locked = True
    .Columns(6).Width = 800  'amount
    .Columns(6).NumberFormat = "#0.00"
    .Columns(6).Alignment = dbgRight
    
    .Columns(7).Caption = "B.E.D %"
    .Columns(7).Width = 675.2126   'bed %
    .Columns(7).NumberFormat = "#0.00"
    .Columns(7).Alignment = dbgRight
    .Columns(7).Visible = False
    
    .Columns(8).Caption = "B.E.D Amt"
    .Columns(8).Locked = True
    .Columns(8).Width = 900  'bed amt
    .Columns(8).NumberFormat = "#0.00"
    .Columns(8).Alignment = dbgRight
      .Columns(8).Visible = False
    
    .Columns(11).Caption = "Tax %"
    .Columns(11).Width = 600  'St %
    .Columns(11).NumberFormat = "#0.00"
    .Columns(11).Alignment = dbgRight
       .Columns(11).Visible = False
    .Columns(12).Caption = " Tax Amt."
    .Columns(12).Locked = True
    .Columns(12).Width = 800  'St_amt
    .Columns(12).NumberFormat = "#0.00"
    .Columns(12).Alignment = dbgRight
      .Columns(12).Visible = False
    
    
    .Columns(13).Caption = "Surcharge %"
    .Columns(13).Width = 1200  'Totalamt
    .Columns(13).NumberFormat = "#0.00"
    .Columns(13).Alignment = dbgRight
    
      .Columns(13).Visible = False
    
    .Columns(14).Caption = "Surchatge Amt."
    .Columns(14).Locked = True
    .Columns(14).Width = 1300 'sc amt
    .Columns(14).NumberFormat = "#0.00"
    .Columns(14).Alignment = dbgRight
      .Columns(14).Visible = False
    .Columns(15).Caption = "      IT %."
    .Columns(15).Width = 800  'incometax %
    .Columns(15).NumberFormat = "#0.000"
    .Columns(15).Alignment = dbgRight
      .Columns(15).Visible = False
    
    
    .Columns(16).Caption = "   IT Amt."
    .Columns(16).Locked = True
    .Columns(16).Width = 800  'incometax amt
    .Columns(16).NumberFormat = "#0.00"
    .Columns(16).Alignment = dbgRight
      .Columns(16).Visible = False
    .Columns(17).Caption = "ITSurcharge %."
    .Columns(17).Width = 1500  'incometax surcharge
    .Columns(17).NumberFormat = "#0.00"
    .Columns(17).Alignment = dbgRight
      .Columns(17).Visible = False
    .Columns(18).Caption = "ITSurcharge Amt."
    .Columns(18).Locked = True
    .Columns(18).Width = 1500 'sc amt
    .Columns(18).NumberFormat = "#0.00"
    .Columns(18).Alignment = dbgRight
      .Columns(18).Visible = False
    .Columns(19).Caption = "      Total"
    .Columns(19).Locked = True
    .Columns(19).Width = 800  'Total amt
    .Columns(19).NumberFormat = "#0.00"
    .Columns(19).Alignment = dbgRight
    
    .Columns(21).Caption = "Edu.Cess Per %"
    .Columns(21).Width = 1300
    .Columns(21).NumberFormat = "#0.00"
    .Columns(21).Alignment = dbgRight
      .Columns(21).Visible = False
    .Columns(22).Caption = "Edu.Cess Amt"
    .Columns(22).Locked = True
    .Columns(22).Width = 1250
    .Columns(22).NumberFormat = "#0.00"
    .Columns(22).Alignment = dbgRight
      .Columns(22).Visible = False
    .Columns(23).Caption = "          Cess %"
    .Columns(23).Locked = False
    .Columns(23).Width = 1250
    .Columns(23).NumberFormat = "#0.00"
    .Columns(23).Alignment = dbgRight
       .Columns(23).Visible = False
    .Columns(24).Caption = "        Cess Amt"
    .Columns(24).Locked = True
    .Columns(24).Width = 1250
    .Columns(24).NumberFormat = "#0.00"
    .Columns(24).Alignment = dbgRight
      .Columns(24).Visible = False
    .Columns(26).Caption = "          Others"
    .Columns(26).Locked = False
    .Columns(26).Width = 1250
    .Columns(26).NumberFormat = "#0.00"
    .Columns(26).Alignment = dbgRight

    .Columns(27).Caption = "H.Sc Cess Per %"
    .Columns(27).Width = 1300
    .Columns(27).NumberFormat = "#0.00"
    .Columns(27).Alignment = dbgRight
      .Columns(27).Visible = False
    .Columns(28).Caption = "H.Sc Cess Amt"
    .Columns(28).Locked = True
    .Columns(28).Width = 1250
    .Columns(28).NumberFormat = "#0.00"
    .Columns(28).Alignment = dbgRight
      .Columns(28).Visible = False
    .Columns(29).Caption = "      TCS %"
    .Columns(29).Width = 1000
    .Columns(29).NumberFormat = "#0.00"
    .Columns(29).Alignment = dbgRight
      .Columns(29).Visible = True
    .Columns(30).Caption = "    TCS Amt"
    .Columns(30).Locked = True
    .Columns(30).Width = 1000
    .Columns(30).NumberFormat = "#0.00"
    .Columns(30).Alignment = dbgRight
      .Columns(30).Visible = True
    .Columns(31).Caption = "Edu.Cess on TCS %"
    .Columns(31).WrapText = True
    .Columns(31).Width = 1750
    .Columns(31).NumberFormat = "#0.00"
    .Columns(31).Alignment = dbgRight
      .Columns(31).Visible = False
    .Columns(32).Caption = "Edu. Cess on TCS Amt"
    .Columns(32).Locked = True
    .Columns(32).Width = 1750
    .Columns(32).NumberFormat = "#0.00"
    .Columns(32).Alignment = dbgRight
      .Columns(32).Visible = False
    .Columns(33).Caption = "HS. Cess on TCS %"
    .Columns(33).WrapText = True
    .Columns(33).Width = 1750
    .Columns(33).NumberFormat = "#0.00"
    .Columns(33).Alignment = dbgRight
          .Columns(33).Visible = False
    .Columns(34).Caption = "HS. Cess on TCS Amt"
    .Columns(34).Locked = True
    .Columns(34).WrapText = True
    .Columns(34).Width = 1750
    .Columns(34).NumberFormat = "#0.00"
    .Columns(34).Alignment = dbgRight
      .Columns(34).Visible = False
    .Columns(20).Visible = False
'    .Columns(21).Width = 1800
'    .Columns(22).Width = 1800
    .Columns(43).NumberFormat = "#0.00"
    .Columns(44).Caption = "GST_ID"
    .Columns(44).Visible = True
    .Columns(44).Width = 1500
    .Columns(44).Locked = True
End With
    grdDataGrid.Columns("IGST Amt").Width = 1000
    grdDataGrid.Columns("SGST Amt").Width = 1000
    grdDataGrid.Columns("CGST Amt").Width = 1000
    grdDataGrid.Columns("IGST %").Width = 660
    grdDataGrid.Columns("SGST %").Width = 680
    grdDataGrid.Columns("CGST %").Width = 680
    grdDataGrid.Columns(42).Caption = "Packing Charges Amt"
End Sub

Private Sub Form_Resize()
   On Error Resume Next
        'GrdDatagrid.Columns(1).Width = 5084.788
        If Gbl_MenuName = "scinvoice" Then
            SSTab2.Width = Me.Width - 2000
            grdDataGrid.Width = SSTab2.Width - 200
        End If
        Gbl_MenuName = ""
        stbar.Panels(2).Width = Me.Width - (stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)
End Sub

 

Private Sub grddatagrid_AfterColUpdate(ByVal ColIndex As Integer)

Dim row As Integer

On Error GoTo GrdDatagrid_AfterColUpdate_Error
  Select Case ColIndex
    Case 7, 9, 11, 13, 15, 17, 22, 24, 27, 29, 31, 33
              Call ToNumPer(grdDataGrid, 5, ColIndex - 1)
    End Select
    
    If Opt = "add" Or Opt = "mod" Then
            Call INVCALC
    'If (grddatagrid.Col = 15) Or (grddatagrid.Col = 4) Or (grddatagrid.Col = 5) Or (grddatagrid.Col = 7) Or (grddatagrid.Col = 12) Or (grddatagrid.Col = 11) Or (grddatagrid.Col = 26) Then Call INVCALC
    End If
    
    
  '  If UCase(CustId) = "SARANYA" Then
           
        
 If UCase(CustId) = "SARANYA" Or UCase(CustId) = "JTCL" Then
        
 Select Case grdDataGrid.Col
 
 
 Case 5
           grdDataGrid.row = IIf(grdDataGrid.row < 0, 0, grdDataGrid.row)
           Set Rs = New Recordset
           If Opt = "add" Then
                Rs.Open "Exec sp_ScrapStock  '" & Divcode & "' , '" & grdDataGrid.Columns(2).Text & "', '" & grdDataGrid.Columns(2).Text & "'", DB, adOpenStatic
           ElseIf Opt = "mod" Then
                Rs.Open "Exec sp_ScrapStockMod  '" & Divcode & "' , '" & grdDataGrid.Columns(2).Text & "','" & txtfields(1).Text & "'", DB, adOpenStatic
           End If
           If Opt = "add" Or Opt = "mod" Then
                If Not Rs.EOF Then
                   If Rs!closeqty < Val(grdDataGrid.Columns(5).Text) Then
                         msqlstr = " Available Stock :  " & CStr(Rs!closeqty)
                         MsgBox msqlstr, vbCritical, head
                         grdDataGrid.Col = 4
                         grdDataGrid.Columns(5).Text = 0
                         Call INVCALC
                         grdDataGrid.SetFocus
                         
                 End If
                Else
                     MsgBox "Current Stock is 0.00", vbCritical, head
                     grdDataGrid.Col = 2
                     grdDataGrid.SetFocus
                End If
           End If

End Select
End If
    
'    End If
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


Exit Sub
GrdDatagrid_AfterColUpdate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure grddatagrid_AfterColUpdate of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub grddatagrid_KeyDown(KeyCode As Integer, Shift As Integer)

On Error GoTo grddatagrid_KeyDown_Error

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

    If UCase(CustId) = "COTTON" Or UCase(CustId) = "SARANYA" Then
        If grdDataGrid.Col = 41 And (ADOSECONDARYRS.RecordCount = ADOSECONDARYRS.AbsolutePosition) Then
            If Opt = "add" Then
                ADOSECONDARYRS.AddNew
                grdDataGrid.Col = 3
                grdDataGrid.SetFocus
            End If
        End If
    Else
        'If grdDataGrid.Col = 34 And (ADOSECONDARYRS.RecordCount = ADOSECONDARYRS.AbsolutePosition) And grdDataGrid.Columns(15).Text <> "" Then
        If grdDataGrid.Col = 29 And (ADOSECONDARYRS.RecordCount = ADOSECONDARYRS.AbsolutePosition) And KeyCode = 9 Then
            If Opt = "add" Then
                ADOSECONDARYRS.AddNew
                grdDataGrid.Col = 3
                grdDataGrid.SetFocus
            End If
        End If
    End If

   

Exit Sub
grddatagrid_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure GRDDATAGRID_KeyDown of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)
On Error GoTo GrdDatagrid_KeyPress_Error
    If Opt = "add" Or Opt = "mod" Then
  Select Case grdDataGrid.Col
    Case 2
        stbar.Panels(2).Text = " Select Code form the List"
    Case 4
        stbar.Panels(2).Text = " Enter Rate a maximum of 5 Numbers with a maximum of 2 decimals"
    Case 5
        stbar.Panels(2).Text = " Enter Qty maximum of 12 numbers 3 decimals"
    Case 11
        stbar.Panels(2).Text = " Enter Tax % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 13
        stbar.Panels(2).Text = " Enter Surcharge % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 9
        stbar.Panels(2).Text = " Enter A.E.D % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 7
        stbar.Panels(2).Text = " Enter B.E.D % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 15
        stbar.Panels(2).Text = " Enter IT % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 17
        stbar.Panels(2).Text = " Enter IT Surcharge % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 21
        stbar.Panels(2).Text = " Enter Edu. Cess % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 23
        stbar.Panels(2).Text = " Enter Cess % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 27
        stbar.Panels(2).Text = " Enter H.Sc Cess % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 29
        stbar.Panels(2).Text = " Enter TCS % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 31
        stbar.Panels(2).Text = " Enter Edu. Cess on TCS % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 33
        stbar.Panels(2).Text = " Enter H.Sc Cess on TCS % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case Else
        stbar.Panels(2).Text = " "
    
    End Select
 End If
    
    If Not KeyAscii = 9 Then
    If Opt = "add" Or Opt = "mod" Then
        With grdDataGrid
    
        Select Case .Col
            Case 2
                Call ToAlphanum(txtfields(Index), 6, KeyAscii)
            Case 5
                ToNum grdDataGrid, 8, KeyAscii, 1
            Case 4
                ToNum grdDataGrid, 12, KeyAscii, 1
            Case 6, 8, 10, 12, 14, 16, 18, 19, 21, 23, 26, 28, 30, 32, 34
                ToNum grdDataGrid, 10, KeyAscii, 2
            Case 7, 9, 11, 13, 15, 17, 22, 24, 27, 29, 31, 33
                ToNum grdDataGrid, 3, KeyAscii, 2
        End Select
    End With
        
    End If
    End If


Exit Sub
GrdDatagrid_KeyPress_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure GRDDATAGRID_KeyPress of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub grdDataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error Resume Next
If Opt = "add" Then
If UCase(Cust_Id) <> "KALSOFTE" Then
    Select Case LastCol
 
        Case 3
        
        
        
            Set Rs = New Recordset
            Rs.Open "Select scrdesc from ig_scraptype where  scrdesc='" & grdDataGrid.Columns(3).Text & "'", DB, adOpenStatic
''            If rs.EOF Then
''                Frame6.Visible = True
''                Frame6.ZOrder
''                listlb.Caption = "Scrap Listing"
''                ksldesc1.conn = connectstring
''                ksldesc1.Table = "ig_scrapRATE A,IG_SCRAPTYPE B where A.DIVCODE=B.DIVCODE AND A.SCRTYP=B.SCRTYP AND A.divcode='" & divcode & "'"
''                ksldesc1.listfield1 = "B.SCRDESC"
''                ksldesc1.listfield2 = "A.SCRTYP"
''                ksldesc1.SetFocus
''                Exit Sub
''            End If

            
            If Rs.RecordCount = 0 Then
               
 ' commented on 31-03-18 by mariyaiya
'                 If UCase(CustId) = "SARANYA" Then
'                   If Trim(txtTaxCode.Text) = "" Then
'                   MsgBox "Please select Tax Code", vbInformation, head
'                   SSTab1.Tab = 1
'                   txtTaxCode.SetFocus
'                   Exit Sub
'                  End If
'                  End If
                  
                    stbar.Panels(2) = "Select Scrap Ccode from the Lsit"
                    LookUp.clear = True
'                    LookUp.query = "select a.scrtyp""Code"",b.scrdesc""Description"",Rate from ig_scrapRATE A,IG_SCRAPTYPE B where A.DIVCODE=B.DIVCODE AND A.SCRTYP=B.SCRTYP AND A.divcode='" & divcode & "' and '" & Format(MaskEdBox1(0).Text, "yyyymm") & "'  between a.from_yearmon and a.to_yearmon "
                   'LookUp.query = "select a.scrtyp""Code"",b.scrdesc""Description"" from ig_scrapRATE A,IG_SCRAPTYPE B where A.DIVCODE=B.DIVCODE AND A.SCRTYP=B.SCRTYP AND A.divcode='" & divcode & "' and left(a.from_yearmon,4) between " & Format(Year(yfdate), "0000") & " and " & Format(Year(yldate), "0000") & " and right(a.from_yearmon,2)>= " & Format(Month(yfdate), "00") & " and left(a.to_yearmon,4) between " & Format(Year(yfdate), "0000") & " and " & Format(Year(yldate), "0000")
                    If UCase(CustId) = "SARANYA" Then
                        msqlstr = ""
                        msqlstr = msqlstr + "  select y.scrtyp AS [Product ID],y.scrdesc[Description] ,sum(x.rec)AS [Recd. Qty] ,sum(x.isu) as [Invoiced Qty], sum(x.rec -x.isu ) AS [Balance Qty],ISNULL(Y.HSN,'') ""HSN"" "
                        msqlstr = msqlstr + "  From"
                        msqlstr = msqlstr + "  (SELECT divcode,scrtyp AS scrtype,sum(isnull(Qty,0))AS rec ,0 as isu FROM ig_wrecdt"
                        msqlstr = msqlstr + "  where divcode ='" & Divcode & "'   GROUP BY divcode, scrtyp"
                        msqlstr = msqlstr + "  Union"
                        msqlstr = msqlstr + "  SELECT a.divcode,prod_code AS scrtype ,0 as rec, sum(isnull(qty,0)) isu FROM ig_winvdt a inner join ig_winvhd b on a.divcode=b.divcode and a.invono=b.invono and a.inv_type=b.inv_type"
                        msqlstr = msqlstr + "  where a.divcode ='" & Divcode & "' and isnull(b.cancelled,'N')<>'Y' GROUP BY a.divcode,prod_code )x INNER JOIN IG_SCRAPTYPE y  ON x.divcode =y.divcode AND x.scrtype = y.scrtyp  GROUP BY scrtyp,scrdesc,Y.HSN having sum(x.rec -x.isu ) > 0 "
                        LookUp.query = msqlstr
                        LookUp.ALIGN = "1500,4000,900,900,900"
                    Else
                        LookUp.query = "select scrtyp""Product ID"",scrdesc""Description"",ISNULL(HSN,'') ""HSN"" from IG_SCRAPTYPE where divcode='" & Divcode & "'"
                        LookUp.ALIGN = "1500,4500"
                    End If
                    
                    LookUp.DefCol = "Description"
                    'LookUp.ALIGN = "1500,4500,1500"
                    LookUp.Caption = "Scrap Detail Listing"
                    LookUp.Show vbModal
                    
                        If LookUp.Cancel = False Then
                            grdDataGrid.Columns(2).Text = LookUp.Fields(0)
                            grdDataGrid.Columns(3).Text = LookUp.Fields(1)
                          
                           ' GRDDATAGRID.Columns(35).Text = LookUp.Fields("HSN")
                            HSNId = LookUp.Fields("HSN")
                            If HSNId = "" Then
                                    MsgBox "HSN Code Cannot be empty for the Scrap Code " + HSNId, vbInformation, head
                                    grdDataGrid.Col = 2
                                    grdDataGrid.Enabled = True
                                    grdDataGrid.Visible = True
                                    grdDataGrid.EditActive = True
                                    grdDataGrid.SetFocus
                                    'Call BUTTON_Click(10)
                                    Exit Sub
                            End If
                            
                            Set Rs = New Recordset
                            Rs.Open "select isnull(rate,0) AS RATE,isnull(st_per,0) st_per ,isnull(sc_per,0) sc_per,isnull(IT_PER,0) AS IT_PER,isnull(ITSC_PER,0) AS ITSC_PER,isnull(BED_PER,0) AS BED_PER,isnull(edu_cessper,0)edu_cessper,isnull(cess_per,0) as cess_per,A.HSC_CESSPER,isnull(TCS_per,0) as TCS_Per,isnull(ECONTCS_per,0) as ECONTCS_PER,isnull(HSONTCS_per,0) as HSONTCS_PER,GST_ID from ig_scrapRATE a  WHERE A.scrtyp='" & Trim(grdDataGrid.Columns(2).Text) & "' and divcode='" & Divcode & "' and " & Format(MaskEdBox1(0).Text, "yyyymm") & "  between from_yearmon and to_yearmon ", DB, adOpenStatic
                            
                            LookUp.clear = True
                            If Not Rs.EOF Then
'                                ItemRate = 0
'                                ItemRate = rs("RATE")
'                                grdDataGrid.Columns(4).Locked = False
'                                 If Len(txtTaxCode.Text) > 0 Then
'                                 Else
                                 grdDataGrid.Columns(44).Text = IIf(IsNull(Rs("GST_ID")), "", Rs("GST_ID"))
                                 If IIf(IsNull(Rs("GST_ID")), "", Rs("GST_ID")) = "" Then
                                    MsgBox "GST_ID Cannot be empty for the Scrap Code ", vbInformation, head
                                    grdDataGrid.Col = 44
                                    grdDataGrid.Enabled = True
                                    grdDataGrid.Visible = True
                                    grdDataGrid.EditActive = True
                                    grdDataGrid.SetFocus
                                    'Call BUTTON_Click(10)
                                    Exit Sub
                                 End If
'
                                grdDataGrid.Columns(4).Locked = True
                                grdDataGrid.Columns(4).Text = Rs("RATE")
                                grdDataGrid.Columns(4).Locked = False
                                grdDataGrid.Columns(7).Text = Rs("BED_PER")
                                
                              
'                                If Val(ItemRate) > 0 And Val(grdDataGrid.Columns(4).Text) = 0 Then
'                                     grdDataGrid.Columns(4).Text = Val(ItemRate)
'                                End If
                               
'                                If UCase(CustId) = "SARANYA" Then
'                                    Set rs1 = New Recordset
'                                    rs1.Open "select st_per from ig_tax where tax_code='" & Me.txtTaxCode.Text & "'", db, adOpenStatic
'                                    If Not rs1.EOF Then
'                                    GRDDATAGRID.Columns(11).Text = rs1("st_per")
'                                Else
'                                    Set rs1 = New Recordset
'                                    rs1.Open "select st_per from ig_tax where tax_code='" & Me.txtTaxCode.Text & "'", db, adOpenStatic
'                                    If Not rs1.EOF Then
'                                    GRDDATAGRID.Columns(11).Text = rs1("st_per")
'
'                                End If
'                                Set rs1 = New Recordset
'                                rs1.Open "select st_per,tax_code from ig_tax where tax_code='" & Me.txtTaxCode.Text & "'", DB, adOpenStatic
'                                If Not rs1.EOF Then
'                                    grdDataGrid.Columns(11).Text = rs1("st_per")
'                                    grdDataGrid.Columns(44).Text = IIf(IsNull(rs1("tax_code")), "", rs1("tax_code"))
'                                    If IGSTFLG = "Y" Then
'                                        grdDataGrid.Columns("CGST %").Text = Val(rs1("st_per") / 2) 'cgstper
'                                        grdDataGrid.Columns("SGST %").Text = Val(rs1("st_per") / 2)
'                                        grdDataGrid.Columns("IGST %").Text = "0"
'                                        grdDataGrid.Columns("IGST Amt").Text = "0"
'                                    Else
'                                        grdDataGrid.Columns("IGST %").Text = IIf(IsNull(rs1("st_per")), 0, rs1("st_per")) ' * IIf(IsNull(rs(8)), 0, rs(8))) / 100, 0)
'                                        grdDataGrid.Columns("SGST Amt").Text = "0"
'                                        grdDataGrid.Columns("CGST Amt").Text = "0"
'                                        grdDataGrid.Columns("CGST %").Text = "0"
'                                        grdDataGrid.Columns("SGST %").Text = "0"
'                                    End If
'                                    grdDataGrid.Columns("HSN Code").Text = HSNId
'
'                                Else
                                    grdDataGrid.Columns(11).Text = Rs("st_per")
                                    grdDataGrid.Columns(44).Text = IIf(IsNull(Rs("GST_ID")), "", Rs("GST_ID"))
                                    grdDataGrid.Columns("HSN Code").Text = HSNId
                                    If IGSTFLG = "Y" Then
                                        grdDataGrid.Columns("CGST %").Text = Val(Rs("st_per") / 2) 'cgstper
                                        grdDataGrid.Columns("SGST %").Text = Val(Rs("st_per") / 2)
                                        grdDataGrid.Columns("IGST %").Text = "0"
                                        grdDataGrid.Columns("IGST Amt").Text = "0"
                                        'strname = grdDataGrid.Columns(44).Text
                                    Else
                                        grdDataGrid.Columns("IGST %").Text = IIf(IsNull(Rs("st_per")), 0, Rs("st_per")) ' * IIf(IsNull(rs(8)), 0, rs(8))) / 100, 0)
                                        grdDataGrid.Columns("SGST Amt").Text = "0"
                                        grdDataGrid.Columns("CGST Amt").Text = "0"
                                        grdDataGrid.Columns("CGST %").Text = "0"
                                        grdDataGrid.Columns("SGST %").Text = "0"
                                    End If
                               ' End If
                                
'                                If IGSTFLG = "Y" Then
'                                        grdDataGrid.Columns("CGST %").Text = Val(Rs("st_per") / 2) 'cgstper
'                                        grdDataGrid.Columns("SGST %").Text = Val(Rs("st_per") / 2)
'                                        grdDataGrid.Columns("IGST %").Text = "0"
'                                        grdDataGrid.Columns("IGST Amt").Text = "0"
'                                Else
'                                        grdDataGrid.Columns("IGST %").Text = IIf(IsNull(Rs("st_per")), 0, Rs("st_per")) ' * IIf(IsNull(rs(8)), 0, rs(8))) / 100, 0)
'                                        grdDataGrid.Columns("SGST Amt").Text = "0"
'                                        grdDataGrid.Columns("CGST Amt").Text = "0"
'                                        grdDataGrid.Columns("CGST %").Text = "0"
'                                        grdDataGrid.Columns("SGST %").Text = "0"
'                                End If
                                grdDataGrid.Columns("HSN Code").Text = HSNId
                                grdDataGrid.Columns(13).Text = Rs("sc_per")
                                
'                                If Val(GRDDATAGRID.Columns(13).Text) = 0 Then
'                                MsgBox "Please Select Tax Code", vbInformation, head
'                                SSTab1.Tab = 1
'                                txtTaxCode.SetFocus
'
'                                Exit Sub
'                                End If
 
                                grdDataGrid.Columns(15).Text = Rs("IT_PER")
                                grdDataGrid.Columns(17).Text = Rs("ITSC_PER")
                                grdDataGrid.Columns(21).Text = Rs("EDU_CESSPER")
                                grdDataGrid.Columns(23).Text = Rs("CESS_PER")
                                grdDataGrid.Columns(27).Text = IIf(IsNull(Rs("HSC_CESSPER")), 0, Rs("HSC_CESSPER"))
                                grdDataGrid.Columns(29).Text = Rs("TCS_per")
                                grdDataGrid.Columns(31).Text = Rs("ECONTCS_per")
                                grdDataGrid.Columns(33).Text = Rs("HSONTCS_per")
                                txtfields(21).Text = Rs("TCS_per")
                                txtfields(22).Text = Rs("ECONTCS_per")
                                txtfields(23).Text = Rs("HSONTCS_per")
                              
                                'grddatagrid.Col = 5
                                'grddatagrid.SetFocus
                            
                            Else
                            
                            Set rs1 = New Recordset
                                rs1.Open "select st_per,tax_code from ig_tax where tax_code='" & Me.txtTaxCode.Text & "' and isnull(taxstatus,'')='Y'", DB, adOpenStatic
                                If Not rs1.EOF Then
                                    grdDataGrid.Columns(11).Text = rs1("st_per")
                                    grdDataGrid.Columns(44).Text = IIf(IsNull(rs1("tax_code")), "", rs1("tax_code"))
                                    If IGSTFLG = "Y" Then
                                        grdDataGrid.Columns("CGST %").Text = Val(rs1("st_per") / 2) 'cgstper
                                        grdDataGrid.Columns("SGST %").Text = Val(rs1("st_per") / 2)
                                        grdDataGrid.Columns("IGST %").Text = "0"
                                        grdDataGrid.Columns("IGST Amt").Text = "0"
                                    Else
                                        grdDataGrid.Columns("IGST %").Text = IIf(IsNull(rs1("st_per")), 0, rs1("st_per")) ' * IIf(IsNull(rs(8)), 0, rs(8))) / 100, 0)
                                        grdDataGrid.Columns("SGST Amt").Text = "0"
                                        grdDataGrid.Columns("CGST Amt").Text = "0"
                                        grdDataGrid.Columns("CGST %").Text = "0"
                                        grdDataGrid.Columns("SGST %").Text = "0"
                                    End If
                                    grdDataGrid.Columns("HSN Code").Text = HSNId
                                   End If
                                 grdDataGrid.Columns("HSN Code").Text = HSNId
                                'grddatagrid.Col = 4
                                'grddatagrid.SetFocus
                            End If
                            
                    Else
                            grdDataGrid.Col = 2
                            grdDataGrid.SetFocus
                            Exit Sub
                    End If
               
            End If
                
                


    End Select
    End If
End If
End Sub


 

 

 

Private Sub lovcancel_Click()
On Error GoTo lovcancel_Click_Error

    Frame6.Visible = False


Exit Sub
lovcancel_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovcancel_Click of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub lovok_Click()
On Error GoTo lovok_Click_Error

    Select Case Ksldesc1.listfield1
        Case "a.INVONO"
            If Opt = "mod" Or Opt = "del" Or Opt = "find" Then
                ''Call moddel(ksldesc1.code, ksldesc1.Description)
            End If
        Case "AREA_CODE"
            txtfields(13).Text = Ksldesc1.Code
            txtfields(14).Text = Ksldesc1.Description
             SSTab1.Tab = 1
            txtfields(29).SetFocus
        Case "SLCODE"
            txtfields(6).Text = Ksldesc1.Code
            txtfields(7).Text = Ksldesc1.Description
            Combo1(0).SetFocus
        Case "carrier_code"
            txtfields(29).Text = Ksldesc1.Code
            txtfields(30).Text = Ksldesc1.Description
            txtfields(34).SetFocus
        Case "bank_code"
            txtfields(12).Text = Ksldesc1.Description
            bank = Ksldesc1.Description
        Case "B.SCRDESC"
            grdDataGrid.Columns(2).Text = Ksldesc1.Description
            grdDataGrid.Columns(3).Text = Ksldesc1.Code
            Set Rs = New Recordset
            Rs.Open "select isnull(rate,0) AS RATE,isnull(st_per,0) st_per ,isnull(sc_per,0) sc_per,isnull(IT_PER,0) AS IT_PER,isnull(ITSC_PER,0) AS ITSC_PER,isnull(BED_PER,0) AS BED_PER,isnull(edu_cessper,0)edu_cessper,isnull(cess_per,0) as cess_per from ig_scrapRATE a WHERE A.scrtyp='" & Ksldesc1.Description & "' and divcode='" & Divcode & "' and " & Format(MaskEdBox1(0).Text, "yyyymm") & "  between from_yearmon and to_yearmon ", DB, adOpenStatic
            If Not Rs.EOF Then
                grdDataGrid.Columns(4).Text = Rs("RATE")
                grdDataGrid.Columns(7).Text = Rs("BED_PER")
                grdDataGrid.Columns(11).Text = Rs("st_per")
                grdDataGrid.Columns(13).Text = Rs("sc_per")
                grdDataGrid.Columns(15).Text = Rs("IT_PER")
                grdDataGrid.Columns(17).Text = Rs("ITSC_PER")
                grdDataGrid.Columns(21).Text = Rs("EDU_CESSPER")
                grdDataGrid.Columns(23).Text = Rs("CESS_PER")
            End If
            grdDataGrid.Col = 5
            grdDataGrid.SetFocus
    End Select
    Buttonframe.Enabled = True
    Frame6.Visible = False


Exit Sub
lovok_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovok_Click of Form ScrapInvoice", vbInformation, head
End Sub

 

Private Sub txtfields_Change(Index As Integer)
On Error GoTo txtfields_Change_Error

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
    
    If Index = 28 Then
           Set RS2 = New Recordset
           RS2.Open "select cname from ig_deladd where slcode= '" & txtfields(6).Text & "' and delcode='" & txtfields(28).Text & "'", DB, adOpenStatic
           If RS2.RecordCount > 0 Then
                txtfields(31).Text = RS2("cname")
           Else
                txtfields(31).Text = ""
           End If
    End If
    
    
    Set RS2 = New Recordset
    RS2.Open "select isnull(GSTSTATECODE,0) GSTSTATECODE,isnull(GSTINNO,'') GSTINNO from FA_SLMAS b where slcode='" & Trim(txtfields(6)) & "'", DB
    If RS2.RecordCount > 0 Then
       STCODE = RS2("GSTSTATECODE")
       txtfields(26).Text = RS2("GSTSTATECODE")
       txtfields(25).Text = RS2("GSTINNO")
    Else
       txtfields(25).Text = ""
       txtfields(26).Text = ""
    End If
    
End If


Exit Sub
txtfields_Change_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_Change of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
If Opt = "add" Or Opt = "mod" Then
    Select Case Index
        Case 12
            stbar.Panels(2) = "Enter Bank code Maximum 3 Characters"
        Case 36
            stbar.Panels(2) = "Enter Preparation Time"
        Case 37
            stbar.Panels(2) = "Enter Removal Time"
        Case 65
            stbar.Panels(2) = "Enter Credit Days maximum 3 integers"
        Case 13
            stbar.Panels(2) = "Enter Despatch To Code maximum 3 Characters"
        Case 15
            stbar.Panels(2) = "Enter Bags to maximum 25 Characters"
        Case 29
            stbar.Panels(2) = "Enter Carrier Code maximum 3 Characters"
        Case 34
            stbar.Panels(2) = "Enter Vehicle No maximum 45 Characters"
        Case 35
            stbar.Panels(2) = "Enter LR Number maximum 20 Characters"
        Case 61
            stbar.Panels(2) = "Enter Consignee Address maximum 30 Characters"
        Case 20
            stbar.Panels(2) = "Enter Remarks maximum 500 Characters"
    End Select
End If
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
txtfields_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_KeyDown of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub TXTFIELDS_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo TXTFIELDS_KeyPress_Error

  Select Case Index
    Case 6
        Call ToAlphanum(txtfields(Index), 7, KeyAscii)
    Case 12
        Call ToAlphanum(txtfields(Index), 20, KeyAscii)
    Case 36, 37
                    If Len(txtfields(Index).Text) = 2 And KeyAscii <> 8 Then
                iKeyAscii = KeyAscii
                KeyAscii = 0
                KeyAscii = 58
                SendKeys Chr(iKeyAscii)
            ElseIf Len(txtfields(Index).Text) = 5 And KeyAscii <> 8 Then
                iKeyAscii = KeyAscii
                KeyAscii = 0
                KeyAscii = 32
                SendKeys Chr(iKeyAscii)
            ElseIf Len(txtfields(Index).Text) > 5 And KeyAscii <> 8 Then
                Call ToUpCase(txtfields(Index), KeyAscii, 8)
                If KeyAscii = 65 Then
                    txtfields(Index).Text = Mid(txtfields(Index).Text, 1, 6) & "AM"
                ElseIf KeyAscii = 80 Then
                    txtfields(Index).Text = Mid(txtfields(Index).Text, 1, 6) & "PM"
                ElseIf (Right(txtfields(Index).Text, 2) <> "AM" And Right(txtfields(Index).Text, 2) <> "PM") Then
                    KeyAscii = 0
                End If
            ElseIf Len(txtfields(Index).Text) < 6 And KeyAscii <> 8 Then
                Call ToNumNew(txtfields(Index), 8, KeyAscii)
            End If
        Case 65
            Call ToNumber(txtfields(Index), 3, KeyAscii)
        Case 6
            Call ToAlphanum(txtfields(Index), 6, KeyAscii)
        Case 15
            Call ToAlphanum(txtfields(Index), 25, KeyAscii)
        Case 29
            Call ToAlphanum(txtfields(Index), 3, KeyAscii)
        Case 34
            Call ToAlphanum(txtfields(Index), 70, KeyAscii)
        Case 35
            Call ToAlphanum(txtfields(Index), 20, KeyAscii)
        Case 61, 62, 63, 64
            Call ToAlphanum(txtfields(Index), 30, KeyAscii)
        
  End Select
    Call ToUpCase(txtfields(Index), KeyAscii)
    

Exit Sub
TXTFIELDS_KeyPress_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure TXTFIELDS_KeyPress of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub txtfields_LostFocus(Index As Integer)
If Index = 36 Or Index = 37 Then
    txtfields(Index).Text = Format(txtfields(Index).Text, "hh:mm:ss")
End If
    If Index = 37 Then
'        If txtfields(36).Text > txtfields(37).Text Then
'            MsgBox " Removal Date must be earlier or equal to Preparation Date", vbInformation, head
'            txtfields(37).Text = ""
'            txtfields(37).SetFocus
'            Exit Sub
'        End If
    End If
    
'    If Index = 20 Then
'        grdDataGrid.row = 0
'        grdDataGrid.Col = 3
''        grddatagrid.SetFocus
'    End If
'
'    If Opt = "add" Or Opt = "mod" Then
'        If Index = 29 Then
'            If TXTFIELDS(29).Text = "" Then
'                'MsgBox "", vbInformation, head
'                'TXTFIELDS(29).SetFocus
'            End If
'        End If
'    End If
    
End Sub

Private Sub txtFields_Validate(Index As Integer, Cancel As Boolean)
On Error GoTo txtFields_Validate_Error
If Opt = "add" Or Opt = "mod" Then
    Select Case Index
    
    Case 13
            Set rs1 = New Recordset
            rs1.Open "select count(*) from ig_AREA WHERE area_code='" & txtfields(13).Text & "'", DB, adOpenStatic
            If rs1(0) > 0 Then
                Set RS2 = New Recordset
                RS2.Open "select name from ig_area where area_code= '" & txtfields(13).Text & "'", DB, adOpenStatic
                txtfields(14).Text = RS2("name")
                SSTab1.Tab = 1
                txtfields(29).SetFocus
                Exit Sub
            Else
                  LookUp.clear = True
                  LookUp.query = "select area_code""Area ID"",Name from ig_area"
                  LookUp.DefCol = "Name"
                  LookUp.ALIGN = "1500,4500"
                  LookUp.Caption = "Area Detail Listing"
                  LookUp.Show vbModal
                  
                   If LookUp.Cancel = False Then
                      txtfields(13).Text = LookUp.Fields(0)
                      txtfields(14).Text = LookUp.Fields(1)
                      LookUp.clear = True
                      'SSTab1.Tab = 1
                      txtfields(15).SetFocus
                  Else
                    txtfields(13).Text = ""
                    txtfields(14).Text = ""
                    LookUp.clear = True
                    txtfields(13).SetFocus
                    Exit Sub
                  End If

            End If
  
        Case 6

             Set rs3 = New Recordset
              rs3.Open "select slcode,slname,isnull(GSTSTATECODE,'0') GSTSTATECODE,isnull(GSTINNO,'') GSTINNO from fa_slmas where slcode like 'D%' and slcode='" & Trim(txtfields(6).Text) & "' and isnull(isactive,'N')='Y' ", DB, adOpenStatic
''                    Frame6.Visible = True
''                    Frame6.Enabled = True
''                    Frame6.ZOrder
''                    listlb.Caption = "Supplier List"
''                    ksldesc1.conn = connectstring
''                    ksldesc1.Table = "FA_SLMAS WHERE SLCODE LIKE 'D%'"
''                    ksldesc1.listfield1 = "SLCODE"
''                    ksldesc1.listfield2 = "SLNAME"
''                    ksldesc1.SetFocus
             If rs3.RecordCount = 0 Then
                    stbar.Panels(2) = "Select Customer from the List"
                    
                    LookUp.clear = True
                    LookUp.query = "select slcode""Customer ID"",slname""Customer Name"",gstinno ""GSTIN"" from fa_slmas where 1=2" & custstr
                    LookUp.DefCol = "Customer Name"
                    LookUp.ALIGN = "1500,4500,1700"
                    LookUp.Caption = "Customer Listing"
                    LookUp.Show vbModal
                    
                    If LookUp.Cancel = False Then

                            Set rs1 = New Recordset
                            rs1.Open "SELECT isnull(GSTSTATECODE,'0') GSTSTATECODE,isnull(GSTINNO,'') GSTINNO ,ISNULL(SUPPTYPE,'R') SUPPTYPE FROM FA_SLMAS    WHERE SLCODE='" & Trim(LookUp.Fields(0)) & "' and isnull(isactive,'N')='Y' ", DB
                            If rs1.EOF Then
                            'If RS1("GSTSTATECODE") = 0 Then
                                 MsgBox "PLEASE ENTER GST STATE CODE IN CUSTOMER MASTER ", vbInformation, head
                                 Call BUTTON_Click(10)
                                Exit Sub
                           ' End If
                            Else
                                CustType = rs1("supptype")
                            If CustType = "U" Then
                               a = MsgBox("Selected Customer is Unregister Customer .Do You Continue?", vbYesNo, head)
                               If a = 6 Then
                               Else
                                 Call BUTTON_Click(10)
                                 Exit Sub
                               End If
                             End If
                            
                            If rs1("supptype") = "R" Then
                                If rs1("GSTINNO") = "" Then
                                     MsgBox "PLEASE ENTER GST NO IN CUSTOMER MASTER ", vbInformation, head
                                     Call BUTTON_Click(10)
                                    Exit Sub
                                End If
                            End If
                            
                            If rs1("GSTSTATECODE") = "0" Then
                                 MsgBox "PLEASE ENTER GST STATE CODE IN CUSTOMER MASTER ", vbInformation, head
                                 Call BUTTON_Click(10)
                                Exit Sub
                            End If
                            STCODE = rs1("GSTSTATECODE")
                            txtfields(26).Text = rs1("GSTSTATECODE")
                            txtfields(25).Text = rs1("GSTINNO")
                             
                            End If
                            
                            
                            Set rs1 = New Recordset
                            rs1.Open "SELECT A.GSTSTATECODE FROM PP_DIVMAS A INNER JOIN FA_SLMAS B ON   A.GSTSTATECODE=B.GSTSTATECODE  WHERE A.DIVCODE='" & Divcode & "' and a.gststatecode='" & STCODE & "'", DB
                            If Not rs1.EOF Then
                            IGSTFLG = "Y"
                            TAXFLG = True
                            Else
                           IGSTFLG = "N"
                            TAXFLG = True
                            End If
        
                    
                    
                            txtfields(6).Text = LookUp.Fields(0)
                            txtfields(7).Text = LookUp.Fields(1)
                            LookUp.clear = True
                            Combo1(0).SetFocus
                    Else
                            Call BUTTON_Click(10)
                    End If
                    Exit Sub
             Else
                 txtfields(7).Text = rs3("slname")
                 txtfields(26).Text = rs3("GSTSTATECODE")
                 txtfields(25).Text = rs3("GSTINNO")
                 Combo1(0).SetFocus
                 Exit Sub
             End If
           
        Case 29
            Set rs3 = New Recordset
            rs3.Open "select carrier_code,name from ig_carrier where carrier_code='" & txtfields(29).Text & "'", DB, adOpenStatic, adLockBatchOptimistic
            If rs3.RecordCount > 0 Then
                txtfields(29).Text = rs3(0)
                txtfields(30).Text = rs3(1)
                    txtfields(34).SetFocus
            Else
''                Frame6.Visible = True
''                Frame6.Enabled = True
''                Frame6.ZOrder
''                listlb.Caption = "Carrier List"
''                ksldesc1.conn = connectstring
''                ksldesc1.Table = "IG_CARRIER"
''                ksldesc1.listfield1 = "carrier_code"
''                ksldesc1.listfield2 = "name"
''                ksldesc1.SetFocus
                  
                  LookUp.clear = True
                  LookUp.query = "select carrier_code as 'Carrier ID',Name from  ig_carrier"
                  LookUp.DefCol = "Name"
                  LookUp.ALIGN = "1500,4500"
                  LookUp.Caption = "Carrier Detail Listing"
                  LookUp.Show vbModal
                  
                  If LookUp.Cancel = False Then
                        txtfields(29).Text = LookUp.Fields(0)
                        txtfields(30).Text = LookUp.Fields(1)
                        LookUp.clear = True
                        txtfields(34).SetFocus
                  Else
                        MsgBox "Carrier should not be empty!", vbInformation, head
                        txtfields(29).SetFocus
                        Exit Sub
                        
'                        TXTFIELDS(29).Text = ""
'                        TXTFIELDS(30).Text = ""
'                        LookUp.clear = True
'                        TXTFIELDS(34).SetFocus
                  End If

            End If
        Case 65
        Case 28
                    LookUp.clear = True
                    LookUp.query = "select Delcode ,cname ""Name"",gstinno ""GST No."" from ig_deladd where slcode='" & txtfields(6).Text & "'"
                    LookUp.DefCol = "Name"
                    LookUp.ALIGN = "1500,4500,1000"
                    LookUp.Caption = "Deilvery Listing"
                    LookUp.Show vbModal
                    
                    If LookUp.Cancel = False Then
                        txtfields(28).Text = LookUp.Fields(0)
                        txtfields(31).Text = LookUp.Fields(1)
                        LookUp.clear = True
                    Else
                        Exit Sub
                    End If
        Case 12
        If Trim(txtfields(12).Text) <> "" Then
                  LookUp.clear = True
                  LookUp.query = "select distinct bank_code""BankCode"",Name,accountNO from ig_bank"
                  LookUp.Caption = "Bank Listing"
                  LookUp.DefCol = "Name"
                  LookUp.ALIGN = "1500,4500,0"
                  LookUp.Show vbModal
                  
                  If LookUp.Cancel = False Then
                        txtfields(12).Text = LookUp.Fields(1)
                        bank = LookUp.Fields(0)
                        LookUp.clear = True
                  Else
                        txtfields(12).Text = ""
                        Exit Sub
                  End If
                  
            End If
        Case 74
            If Opt = "add" Or Opt = "mod" Then
                Call PACKING_SPLITUP
                Call INVCALC
            End If
        
         Case 15
           SSTab1.Tab = 1
           txtfields(29).SetFocus
           
    End Select

End If
Exit Sub
txtFields_Validate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields_Validate of Form ScrapInvoice", vbInformation, head
End Sub

Public Sub moddel(a As String, B As String, c As String)
On Error GoTo moddel_Error

    If Opt = "mod" Or Opt = "del" Or Opt = "find" Then
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "SHAPE {select divcode,invono,invdt,party_code,party_name,pay_mode,del_date,credit_day,bank,carr_code,lr_number,lrdate,cons_add1,cons_add2,cons_add3,cons_add4,prep_time,rem_time,matl_value,bed_amt,aed_amt,tax,sc_amt,totalamt,vehicleno,EDU_CESSAMT,less_duty,Cess_amt,ITAMT,ITSCAMT,DESPATCH_TO,inv_type,cex_inv_type,cex_inv_no,roundoff,Others,hs_cessamt,bags_det,tax_code,TCS_AMT,EDUCESS_TCSAMT,HSCESS_TCSAMT,remarks,Educess_tcsPer,hscess_tcsPer,tcs_Per,TCSAssValue,TCSToTValue,CGSTAMT,SGSTAMT,IGSTAMT,RCM,podate,Total_Quantity,Entry_Date,Entry_UserID,IsServiceInvoice,Del_Code,pack_chrg,TaxableValue from ig_winvhd where divcode='" & Divcode & "' and inv_type='" & c & "' and invono =  '" & a & "' and invdt='" & Format(B, "yyyy-mm-dd") & "'} AS ParentCMD APPEND " & _
                           "({select divcode,invono,prod_code,prod_desc,Rate,qty,amount,bed_per,bed_amt,aed_per,aed_amt,st_per,st_amt,sc_per,sc_amt,IT_PER,IT_AMT,ITSC_PER,ITSC_AMT,totalamt,INVSNO,EDU_CESSPER,EDU_CESSAMT,Cess_per,Cess_amt,inv_type,Others,hs_cessper,hs_cessamt,TCS_PER,TCS_AMT,EDUCESS_TCSPER,EDUCESS_TCSAMT,HSCESS_TCSPER,HSCESS_TCSAMT,HSN ""HSN Code"",CGSTPER ""CGST %"",CGSTAMT ""CGST Amt"",SGSTPER ""SGST %"",SGSTAMT ""SGST Amt"",IGSTPER ""IGST %"",IGSTAMT ""IGST Amt"",PackChrg_Amt,TaxableValue,GST_ID from ig_winvdt where divcode='" & Divcode & "' and invono = '" & a & "' and inv_type='" & c & "'} AS ChildCMD  RELATE 'DIVCODE' TO 'DIVCODE','invono' TO 'invono' ,'inv_type' TO 'inv_type') AS ChildCMD ", DB, adOpenStatic, adLockBatchOptimistic
                              
        Set ADOSECONDARYRS = New Recordset
        Set ADOSECONDARYRS.DataSource = adoPrimaryRS("childCMD").UnderlyingValue
        Set grdDataGrid.DataSource = ADOSECONDARYRS
        Call bindcontls
        Call disablcontls
        Call gridalign
        If Opt <> "find" Then
            Call adddelmod(BUTTON)
        End If
        If Opt = "mod" Then
            grdDataGrid.AllowUpdate = True
            txtfields(34).Locked = False
            txtfields(35).Locked = False
            txtfields(61).Locked = False
            txtfields(62).Locked = False
            txtfields(63).Locked = False
            txtfields(64).Locked = False
            txtfields(20).Locked = False
        ElseIf Opt = "find" Then
            grdDataGrid.AllowUpdate = False
        End If
    End If


Exit Sub
moddel_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure moddel of Form ScrapInvoice", vbInformation, head
End Sub
Public Sub INVCALC()

'Invoice calculation for Scrap Developed By Ravi.K
On Error GoTo INVCALC_Error

Dim RoffAssval, RoffCess, RoffBed, RoffAed, RoffEdu, RoffTax, RoffHcess, RoffTCS, RoffETCS, RoffHTCS, RoffCgst, RoffSgst, RoffIgst As Integer
Dim Tax_incl_Tcs_Amt As String
Dim tcsincamt, TotQuantity As Double
Dim PackChargeAmt As Double
Dim Pack_Tcs_Amt As Double

Set RSPARA = New Recordset
  RSPARA.Open "SELECT isnull(Tax_incl_Tcs_Amt,'N')Tax_incl_Tcs_Amt,ISNULL(Assvall_Roff,0)Assvall_Roff,ISNULL(Cess_Roff,0)Cess_Roff,ISNULL(Bed_Roff,0)Bed_Roff,ISNULL(Aed_Roff,0)Aed_Roff,ISNULL(Edu_Roff,0)Edu_Roff,ISNULL(Tax_Roff,0)Tax_Roff,isnull(HSCESS_ROFF,0) HSCESS_ROFF,isnull(InvTot_Roff,0) InvTot_Roff,isnull(TCS_Roff,0) TCS_Roff,isnull(ECONTCS_Roff,0) ECONTCS_Roff,isnull(HSONTCS_Roff,0) HSONTCS_Roff,ISNULL(IT_Roff,0)IT_Roff,ISNULL(ITSC_Roff,0)ITSC_Roff,ISNULL(Surcharge_Roff,0)Surcharge_Roff,Tax_Add_Tcs_Flg,isnull(Cgst_Roff,0)Cgst_Roff,isnull(Sgst_Roff,0)Sgst_Roff,isnull(Igst_Roff,0) Igst_Roff FROM IG_WPARAM WHERE  DIVCODE='" & Divcode & "'", DB, adOpenStatic
  
If RSPARA.EOF = False Then
Tax_incl_Tcs_Amt = RSPARA("Tax_incl_Tcs_Amt")
    RoffAssval = RSPARA("Assvall_Roff")
    RoffCess = RSPARA("Cess_Roff")
    RoffBed = RSPARA("Bed_Roff")
    RoffAed = RSPARA("Aed_Roff")
    RoffEdu = RSPARA("Edu_Roff")
    RoffTax = RSPARA("Tax_Roff")
    RoffHcess = RSPARA("HSCESS_ROFF")
    RoffTCS = RSPARA("TCS_Roff")
    RoffETCS = RSPARA("ECONTCS_Roff")
    RoffHTCS = RSPARA("HSONTCS_Roff")
    RoffCgst = RSPARA("Cgst_Roff")
    RoffSgst = RSPARA("Sgst_Roff")
    RoffIgst = RSPARA("Igst_Roff")

End If

    Set rsg = New Recordset
    rsg.Open "SELECT DIVCODE,Tax_Add_Tcs_Flg,isnull(PackCharge_Add_Tax,'N')PackCharge,isnull(PackCharge_Add_Tcs,'N')Pack_Tcs  from ig_WPARAM where divcode = '" & Divcode & "'", DB, adOpenStatic
    If rsg.RecordCount > 0 Then
        If rsg(1) = "Y" Then tcsflg1 = True Else tcsflg1 = False
        If rsg("PackCharge") = "Y" Then PackChargflg = True Else PackChargflg = False
        If rsg("Pack_Tcs") = "Y" Then PackChargTcs = True Else PackChargTcs = False
    End If
 
ROWID = grdDataGrid.row
Dim rs1 As New Recordset
If ADOSECONDARYRS.BOF Then ADOSECONDARYRS.MoveFirst

Assval = 0: BedAmt = 0: AedAmt = 0: TaxAmt = 0: ScAmt = 0
EduAmt = 0: TotAmt = 0: cess_amt = 0: hsamt = 0: ITamt = 0
ITSCamt = 0: oth = 0: TCSamt = 0: ectcsamt = 0: HStcsamt = 0: TCSAssVal = 0: TotQuantity = 0: TotTaxableVal = 0: TotPackChrg_Amt = 0

CGSTAMT = 0: IGSTAMT = 0: SGSTAMT = 0
PackChargeAmt = 0: Pack_Tcs_Amt = 0

ADOSECONDARYRS.MoveFirst

Do While Not ADOSECONDARYRS.EOF

        Set rs1 = New Recordset
        rs1.Open " select * from ig_scraprate where scrtyp = '" & grdDataGrid.Columns(2).Text & "'", DB, adOpenDynamic, adLockOptimistic
        'assvalue
        If Not rs1.EOF Then
                grdDataGrid.Columns(6).Text = Round(Val(grdDataGrid.Columns(4).Text) * Val(grdDataGrid.Columns(5).Text), RoffAssval)
        Else
            If Not IsNull(grdDataGrid.Columns(4).Text) And grdDataGrid.Columns(4).Text <> "" Then
                grdDataGrid.Columns(6).Text = Round(Val(grdDataGrid.Columns(4).Text) * Val(grdDataGrid.Columns(5).Text), RoffAssval)
            End If
         End If
         TotQuantity = TotQuantity + Val(grdDataGrid.Columns(5).Text)
         Assval = Assval + Val(grdDataGrid.Columns(6).Text)
            
        'cess_amt
            
            grdDataGrid.Columns(24).Text = Round(Val(grdDataGrid.Columns(6).Text) * Val(grdDataGrid.Columns(23).Text) / 100, RoffCess)
            cess_amt = cess_amt + Val(grdDataGrid.Columns(24).Text)
            
        'bed_amt
            
            grdDataGrid.Columns(8).Text = Round(Val(grdDataGrid.Columns(6).Text) * Val(grdDataGrid.Columns(7).Text) / 100, RoffBed)
                      
            BedAmt = BedAmt + Val(grdDataGrid.Columns(8).Text)
            
            If Tax_incl_Tcs_Amt = "Y" Then
                tcsincamt = Round((Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(24).Text)) * Val(grdDataGrid.Columns(29).Text) / 100, RoffTCS)
            Else
                tcsincamt = 0
            End If
 ' Packing Charge Amount
           If PackChargflg = True Then
                PackChargeAmt = Val(grdDataGrid.Columns("Packing Charges Amt").Text)
           Else
                PackChargeAmt = 0
           End If
  ' Packing Charge TCS Amount    Calculation
            If PackChargTcs = True Then
                Pack_Tcs_Amt = Val(grdDataGrid.Columns("Packing Charges Amt").Text)
           Else
                Pack_Tcs_Amt = 0
           End If
            
         'tax_amt
'            GRDDATAGRID.Columns(12).Text = Round((Val(GRDDATAGRID.Columns(6).Text) + Val(GRDDATAGRID.Columns(24).Text) + Val(GRDDATAGRID.Columns(8).Text)) * Val(GRDDATAGRID.Columns(11).Text) / 100, RoffTax)
'            TaxAmt = TaxAmt + Val(GRDDATAGRID.Columns(12).Text)
            If Val(grdDataGrid.Columns(11).Text) <> 0 Then
            If IGSTFLG = "Y" Then
              
              'Format(Abs(INFG(TaxAmt, Val(RSPARA("TAX_roff")))), "#.00")
                grdDataGrid.Columns("CGST Amt").Text = Format(Abs(Round(((Val(grdDataGrid.Columns(6).Text) + Val(tcsincamt) + Val(grdDataGrid.Columns(24).Text) + Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(22).Text) + Val(grdDataGrid.Columns(28).Text) + Val(PackChargeAmt)) * Val(grdDataGrid.Columns("CGST %").Text) / 100), Val(RSPARA("Cgst_roff")))), "#.00")
                grdDataGrid.Columns("SGST Amt").Text = Format(Abs(Round(((Val(grdDataGrid.Columns(6).Text) + Val(tcsincamt) + Val(grdDataGrid.Columns(24).Text) + Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(22).Text) + Val(grdDataGrid.Columns(28).Text) + Val(PackChargeAmt)) * Val(grdDataGrid.Columns("SGST %").Text) / 100), Val(RSPARA("Sgst_roff")))), "#.00")
                grdDataGrid.Columns("IGST Amt").Text = 0
                CGSTAMT = CGSTAMT + Val(grdDataGrid.Columns("CGST Amt").Text)
                SGSTAMT = SGSTAMT + Val(grdDataGrid.Columns("SGST Amt").Text)
                grdDataGrid.Columns(12).Text = Format(Abs(Round(Val(grdDataGrid.Columns("SGST Amt").Text) + Val(grdDataGrid.Columns("CGST Amt").Text), Val(RSPARA("TAX_roff")))), "#.00")
            Else
                grdDataGrid.Columns("SGST Amt").Text = 0
                grdDataGrid.Columns("CGST Amt").Text = 0
                grdDataGrid.Columns("IGST Amt").Text = Val(grdDataGrid.Columns(11).Text)
                grdDataGrid.Columns("IGST Amt").Text = Format(Abs(Round(((Val(grdDataGrid.Columns(6).Text) + Val(tcsincamt) + Val(grdDataGrid.Columns(24).Text) + Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(22).Text) + Val(grdDataGrid.Columns(28).Text) + Val(PackChargeAmt)) * Val(grdDataGrid.Columns("IGST %").Text) / 100), Val(RSPARA("Igst_roff")))), "#.00")
                IGSTAMT = IGSTAMT + Val(grdDataGrid.Columns("IGST Amt").Text)
                grdDataGrid.Columns(12).Text = Format(Abs(Round(Val(grdDataGrid.Columns("IGST Amt").Text), Val(RSPARA("TAX_roff")))), "#.00")
            End If
          End If
            'GRDDATAGRID.Columns(12).Text = ((Val(GRDDATAGRID.Columns(6).Text) + Val(GRDDATAGRID.Columns(24).Text) + Val(GRDDATAGRID.Columns(8).Text) + Val(GRDDATAGRID.Columns(22).Text) + GRDDATAGRID.Columns(28).Text) * Val(GRDDATAGRID.Columns(11).Text) / 100)
            TaxAmt = TaxAmt + Val(grdDataGrid.Columns(12).Text)
            
        'IT_amt
            grdDataGrid.Columns(16).Text = ((Val(grdDataGrid.Columns(6).Text)) * Val(grdDataGrid.Columns(15).Text) / 100)
            ITamt = ITamt + Val(grdDataGrid.Columns(16).Text)
            
        'ITSC_amt
            grdDataGrid.Columns(18).Text = ((Val(grdDataGrid.Columns(16).Text)) * Val(grdDataGrid.Columns(17).Text) / 100)
            ITSCamt = ITSCamt + Val(grdDataGrid.Columns(18).Text)
            
        'Education Cess
            grdDataGrid.Columns(22).Text = Round((Val(grdDataGrid.Columns(18).Text) + Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(16).Text)) * Val(grdDataGrid.Columns(21).Text) / 100, RoffEdu)
            EduAmt = EduAmt + Val(grdDataGrid.Columns(22).Text)
        'Hs cess
            grdDataGrid.Columns(28).Text = Round((Val(grdDataGrid.Columns(18).Text) + Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(16).Text)) * Val(grdDataGrid.Columns(27).Text) / 100, RoffHcess)
            hsamt = hsamt + Val(grdDataGrid.Columns(28).Text)
        'sc_amt
            grdDataGrid.Columns(14).Text = ((Val(grdDataGrid.Columns(12).Text)) * Val(grdDataGrid.Columns(13).Text) / 100)
            ScAmt = ScAmt + Val(grdDataGrid.Columns(14).Text)
            
        'tcs
        ' 26-04-2018 Annamlai.S Tcs_per calculate assval* tcs_per
        If UCase(CustId) = "JTCL" Then
        If tcsflg1 = True Then
            TCSAssVal = TCSAssVal + Val(Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(24).Text))
            
            grdDataGrid.Columns(30).Text = Round((Val(grdDataGrid.Columns(6).Text)) * Val(grdDataGrid.Columns(29).Text) / 100, RoffTCS)
            TCSamt = TCSamt + Val(grdDataGrid.Columns(30).Text)
        Else
           TCSAssVal = TCSAssVal + Val(Val(grdDataGrid.Columns(6).Text))
           grdDataGrid.Columns(30).Text = Round((Val(grdDataGrid.Columns(6).Text)) * Val(grdDataGrid.Columns(29).Text) / 100, RoffTCS)
           TCSamt = TCSamt + Val(grdDataGrid.Columns(30).Text)
        End If
        Else
            
            If tcsflg1 = True Then
                TCSAssVal = TCSAssVal + Val(Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(24).Text) + Val(grdDataGrid.Columns(12).Text) + Val(Pack_Tcs_Amt))
                
                grdDataGrid.Columns(30).Text = Round((Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(24).Text) + Val(grdDataGrid.Columns(12).Text) + Val(Pack_Tcs_Amt)) * Val(grdDataGrid.Columns(29).Text) / 100, RoffTCS)
                TCSamt = TCSamt + Val(grdDataGrid.Columns(30).Text)
            Else
               TCSAssVal = TCSAssVal + Val(Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(24).Text) + Val(Pack_Tcs_Amt))
               grdDataGrid.Columns(30).Text = Round((Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(24).Text) + Val(Pack_Tcs_Amt)) * Val(grdDataGrid.Columns(29).Text) / 100, RoffTCS)
               TCSamt = TCSamt + Val(grdDataGrid.Columns(30).Text)
            End If
        End If
        'ECONTCS
            grdDataGrid.Columns(32).Text = Round((Val(grdDataGrid.Columns(30).Text)) * (Val(grdDataGrid.Columns(31).Text) / 100), RoffETCS)
            ectcsamt = ectcsamt + Val(grdDataGrid.Columns(32).Text)
        'HSONTCS
            grdDataGrid.Columns(34).Text = Round((Val(grdDataGrid.Columns(30).Text)) * Val(grdDataGrid.Columns(33).Text) / 100, RoffHTCS)
            HStcsamt = HStcsamt + Val(grdDataGrid.Columns(34).Text)
        'TOTAL
            
        'less duty
        If chk_duty.value = 1 Then
            'TotAmt + Assval + TaxAmt + ScAmt - BedAmt - EDUAMT-HSAMT
            grdDataGrid.Columns(19).Text = Val(grdDataGrid.Columns(12).Text) + Val(grdDataGrid.Columns(14).Text) + Val(grdDataGrid.Columns(16).Text) + Val(PackChargeAmt) + Val(grdDataGrid.Columns(18).Text) + Val(grdDataGrid.Columns(6).Text) - Val(grdDataGrid.Columns(8).Text) - Val(grdDataGrid.Columns(22).Text) - Val(grdDataGrid.Columns(28).Text)
        Else
            'TotAmt + Assval + BedAmt + TaxAmt + ScAmt + EDUAMT+HSAMT
            grdDataGrid.Columns(19).Text = Round(Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(12).Text) + Val(grdDataGrid.Columns(14).Text) + Val(grdDataGrid.Columns(16).Text) + Val(grdDataGrid.Columns(18).Text) + Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(22).Text) + Val(grdDataGrid.Columns(24).Text) + Val(grdDataGrid.Columns(26).Text) + Val(grdDataGrid.Columns(28).Text) + Val(Val(grdDataGrid.Columns(30).Text)) + Val(Val(grdDataGrid.Columns(34).Text)) + Val(grdDataGrid.Columns(32).Text) + Val(PackChargeAmt))
        End If
        
         ' Taxable value
                                                        ''Assable value                             CEss valve                      Packing Charge Amount
         grdDataGrid.Columns("TaxableValue").Text = Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(24).Text) + Val(grdDataGrid.Columns("Packing Charges Amt").Text)
         TotTaxableVal = TotTaxableVal + (Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(24).Text) + Val(grdDataGrid.Columns("Packing Charges Amt").Text))
         TotPackChrg_Amt = TotPackChrg_Amt + Val(grdDataGrid.Columns("Packing Charges Amt").Text)
         
         TotAmt = Round(grdDataGrid.Columns(19).Text + TotAmt)
         'Others
            oth = oth + Val(grdDataGrid.Columns(26).Text)
            
        ADOSECONDARYRS.MoveNext
        
    Loop
    
    
    If ADOSECONDARYRS.RecordCount > 0 Then
        ADOSECONDARYRS.AbsolutePosition = IIf(ROWID < 0, 0, ROWID) + 1
    End If
    txtfields(27).Text = Format(TotQuantity, "#.000")
   
  Set RSPARA = New Recordset
  RSPARA.Open "SELECT ISNULL(Assvall_Roff,0)Assvall_Roff,ISNULL(Cess_Roff,0)Cess_Roff,ISNULL(Bed_Roff,0)Bed_Roff,ISNULL(Aed_Roff,0)Aed_Roff,ISNULL(Edu_Roff,0)Edu_Roff,ISNULL(Tax_Roff,0)Tax_Roff,isnull(HSCESS_ROFF,0) HSCESS_ROFF,isnull(InvTot_Roff,0) InvTot_Roff,isnull(TCS_Roff,0) TCS_Roff,isnull(ECONTCS_Roff,0) ECONTCS_Roff,isnull(HSONTCS_Roff,0) HSONTCS_Roff,ISNULL(IT_Roff,0)IT_Roff,ISNULL(ITSC_Roff,0)ITSC_Roff,ISNULL(Surcharge_Roff,0)Surcharge_Roff,Tax_Add_Tcs_Flg FROM IG_WPARAM WHERE  DIVCODE='" & Divcode & "'", DB, adOpenStatic
  If Not RSPARA.EOF Then
  On Error Resume Next
    txtfields(46).Text = Format(oth, "#.00")
 
    txtfields(33).Text = Format(Abs(INFG(TotTaxableVal, 2)), "#.00")
    txtfields(32).Text = Format(Abs(INFG(TotPackChrg_Amt, 2)), "#.00")
    txtfields(40).Text = Format(Abs(INFG(Assval, Val(RSPARA("Assvall_roff")))), "#.00") ' Round(Format(Assval, "#0.00"))
    txtfields(43).Text = Format(Abs(INFG(BedAmt, Val(RSPARA("BED_roff")))), "#.00") 'Round(Format(BedAmt, "#0.00"))
    txtfields(44).Text = Format(Abs(INFG(TaxAmt, Val(RSPARA("TAX_roff")))), "#.00")  'Round(Format(TaxAmt, "#0.00"))
    txtfields(45).Text = Format(Abs(INFG(ScAmt, Val(RSPARA("Surcharge_Roff")))), "#.00")  'Round(Format(ScAmt, "#0.00"))
    txtfields(0).Text = Format(Abs(INFG(EduAmt, Val(RSPARA("Edu_Roff")))), "#.00")   'Round(Format(EduAmt, "#0.00"))
    txtfields(2).Text = Format(Abs(INFG(cess_amt, Val(RSPARA("Cess_Roff")))), "#.00")   'Round(Format(cess_amt, "#0.00"))
    txtfields(3).Text = Format(Abs(INFG(ITamt, Val(RSPARA("IT_Roff")))), "#.00")   'Round(Format(ITamt, "#0.00"))
    txtfields(4).Text = Format(Abs(INFG(ITSCamt, Val(RSPARA("ITSC_Roff")))), "#.00")   'Round(Format(ITSCamt, "#0.00"))
    txtfields(11).Text = Format(Abs(INFG(hsamt, Val(RSPARA("Hscess_Roff")))), "#.00")   'Round(Format(hsamt, "#0.00"))
    txtfields(19).Text = Format(Abs(INFG(TCSamt, Val(RSPARA("TCS_Roff")))), "#.00")   'Round(Format(tcsamt, "#0.00"))
    txtfields(18).Text = Format(Abs(IIf(INFG(ectcsamt, Val(RSPARA("ECONTCS_Roff"))) = "", 0, INFG(ectcsamt, Val(RSPARA("ECONTCS_Roff"))))), "#.00")        'Round(Format(ectcsamt, "#0.00"))
    txtfields(17).Text = Format(Abs(IIf(INFG(HStcsamt, Val(RSPARA("HSONTCS_Roff"))) = "", 0, INFG(HStcsamt, Val(RSPARA("HSONTCS_Roff"))))), "#.00") 'Round(Format(hstcsamt, "#0.00"))
    
    
        
    txtfields(110).Text = Format(Abs(INFG(CGSTAMT, Val(RSPARA("TAX_roff")))), "#.00")
    txtfields(109).Text = Format(Abs(INFG(SGSTAMT, Val(RSPARA("TAX_roff")))), "#.00")
    txtfields(108).Text = Format(Abs(INFG(IGSTAMT, Val(RSPARA("TAX_roff")))), "#.00")
    txtfields(24).Text = Format(TCSAssVal, "#0.00")
    
    grdDataGrid.row = ROWID
    txtfields(10).Text = Val(txtfields(10).Text)
    
    ' - round off total amount
     txtfields(47).Text = Format(Val(txtfields(40).Text) + Val(txtfields(43).Text) + Val(txtfields(44).Text) + Val(txtfields(45).Text) + Val(txtfields(0).Text) + Val(txtfields(2).Text) + Val(txtfields(3).Text) + Val(txtfields(4).Text) + Val(txtfields(11).Text) + Val(txtfields(19).Text) + Val(txtfields(18).Text) + Val(txtfields(32).Text) + Val(txtfields(17).Text) + Val(txtfields(46).Text), "#.00")
    If RSPARA("InvTot_Roff") = 0 Then
            If InStr(CStr(txtfields(47).Text), ".") > 0 Then
                  tmprnd = Mid(CStr(txtfields(47).Text), InStr(CStr(txtfields(47).Text), "."), 4)
                    If Right(tmprnd, 1) >= 5 Then
                        txtfields(47).Text = Format(txtfields(47).Text, "#########0.00")
                    End If
                    Round1 = Mid(CStr(txtfields(47).Text), InStr(CStr(txtfields(47).Text), "."), 3)
                    If Round1 <= 0.5 Then
                        txtfields(10).Text = Format("-" & Round1, "#0.00")
                        txtfields(47).Text = Format(txtfields(47).Text - Round1, "#0.00")
                    Else
                        txtfields(10).Text = Format(1 - Round1, "#0.00")
                        txtfields(47).Text = Format(txtfields(47).Text + (1 - Round1), "#0.00")
                    End If
             End If
    Else
        txtfields(47).Text = Format(Abs(INFG(txtfields(47).Text, Val(RSPARA("InvTot_Roff")))), "#.00")   'Round(Format(hstcsamt, "#0.00"))
    End If
    
End If
Exit Sub
INVCALC_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure INVCALC of Form ScrapInvoice", vbInformation, head
    
End Sub

Private Sub txtTaxCode_Change()
On Error GoTo txtTaxCode_Change_Error
If Opt <> "add" Then
Set rr = New Recordset
rr.Open " select tax_code,description from ig_tax where tax_code ='" & txtTaxCode.Text & "'", DB
If Not rr.EOF Then
    txtfields(16).Text = rr("description")
Else
    txtfields(16).Text = " "
End If
End If


Exit Sub
txtTaxCode_Change_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtTaxCode_Change of Form ScrapInvoice", vbInformation, head
End Sub

Private Sub txtTaxCode_GotFocus()
If Opt = "add" Or Opt = "mod" Then
    stbar.Panels(2) = "Enter Tax Code maximum 3 Characters"
End If
End Sub

Private Sub txtTaxCode_KeyPress(KeyAscii As Integer)
If Opt = "add" Or Opt = "mod" Then
    Call ToAlphanum(txtfields(Index), 15, KeyAscii)
End If
End Sub

Private Sub txtTaxCode_LostFocus()
On Error GoTo txtTaxCode_LostFocus_Error
If Opt = "add" Or Opt = "mod" Then
Set rr = New Recordset
rr.Open " select tax_code,description from ig_tax where tax_code ='" & txtTaxCode.Text & "' and isnull(taxstatus,'')='Y'", DB
If rr.RecordCount = 0 Then
        stbar.Panels(2).Text = "Select  Tax Code  from the List"
        LookUp.clear = True
        LookUp.query = "select tax_code as [GST Type],Description from ig_tax where isnull(taxstatus,'')='Y' "
        LookUp.DefCol = "Description"
        LookUp.Caption = "Tax Listing"
        LookUp.ALIGN = "2000,4000"
        LookUp.Show vbModal
        If LookUp.Cancel = False Then
            txtTaxCode = LookUp.Fields(0)
            txtfields(16).Text = LookUp.Fields(1)
            LookUp.clear = True
        Else
            LookUp.clear = True
             SSTab1.Tab = 0
             grdDataGrid.Col = 3
             grdDataGrid.SetFocus
            Exit Sub
        End If
        Exit Sub
            
Else
      txtTaxCode = rr!tax_code
      txtfields(16).Text = rr!Description

End If
End If
         txtfields(20).SetFocus
Exit Sub
txtTaxCode_LostFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtTaxCode_LostFocus of Form Delorder", vbInformation, head
End Sub


Private Function getTCRecords(SINVTYPE As String) As String
    
    getTCRecords = ""
    strQty = "select ISNULL(tc_code,'0') as TC from IG_INVTYPE where DIVCODE='" & Divcode & "' and INV_TYPE='" & SINVTYPE & "'"
    Set rstgetTC = New ADODB.Recordset
    rstgetTC.Open strQty, DB, adOpenForwardOnly, adLockReadOnly
    If Not rstgetTC.EOF Then
        getTCRecords = rstgetTC("TC")
    Else
        getTCRecords = ""
    End If
    
End Function


Public Sub PACKING_SPLITUP()
Dim totalKgs As Double
Dim fwd_AMT As Double
Dim TAsValues As Double
Dim PrdValue As Double
Dim CValue, HeadValue, ExtraValue  As Double
 
 
totalKgs = 0: fwd_AMT = 0
 If Opt = "add" Or Opt = "mod" Then
If ADOSECONDARYRS.RecordCount > 0 Then
 totalKgs = 0: fwd_AMT = 0: HeadValue = 0: CValue = 0: ExtraValue = 0
 
 
    ADOSECONDARYRS.MoveFirst
Do While Not ADOSECONDARYRS.EOF
    If IsNull(ADOSECONDARYRS("qty")) Or ADOSECONDARYRS("qty") = 0 Then
        ADOSECONDARYRS.Delete
        ' Move to the next record after deletion
        ADOSECONDARYRS.MoveNext
    Else
        ' Only move to the next record if no deletion was done
        ADOSECONDARYRS.MoveNext
    End If
Loop

 
  ADOSECONDARYRS.MoveFirst
    Do While Not ADOSECONDARYRS.EOF
        If ADOSECONDARYRS("qty") > 0 Then
            totalKgs = totalKgs + ADOSECONDARYRS("qty")
        End If
        ADOSECONDARYRS.MoveNext
    Loop

    totalKgs = Format(totalKgs, "#####0.00")
     
        ADOSECONDARYRS.MoveFirst
        Do While Not ADOSECONDARYRS.EOF
 
            If Val(txtfields(74).Text) > 0 Then
                fwd_AMT = Round((Val(txtfields(74).Text) / totalKgs) * Val(ADOSECONDARYRS("qty")), 2)
                CValue = CValue + fwd_AMT
            Else
                fwd_AMT = 0
            End If
            grdDataGrid.Columns("Packing Charges Amt").Text = Val(fwd_AMT)
            ADOSECONDARYRS.MoveNext
        Loop
            
        If Val(txtfields(74).Text) > 0 Then
            HeadValue = Val(txtfields(74).Text)
            If CValue <> HeadValue Then
                ExtraValue = Format(HeadValue - CValue, "#0.00")
                ADOSECONDARYRS.MoveLast
        
                If ADOSECONDARYRS.EOF = False Then
                    ADOSECONDARYRS("PackChrg_Amt") = Val(ADOSECONDARYRS("PackChrg_Amt")) + ExtraValue
                End If
            End If
        End If
                
 End If
 
End If
End Sub


Private Sub InvoiceNoGeneration()

Dim rsg As New ADODB.Recordset
Dim Rs As New ADODB.Recordset
Dim rsgg As New ADODB.Recordset
Dim CExInvoiceNo As String

Set rsg = New Recordset
                  rsg.Open "SELECT DocNoGrp,ISNULL(DIVGRP,'')DIVGRP from ig_doccontrol where DOC_REF='" & txtfields(5).Text & "' AND  doc_type='I' and divcode = '" & Divcode & "' AND YEAR_NO='" & YearNo & "'", DB, adOpenStatic
                  If rsg.RecordCount > 0 Then
                      DocNoGrp = rsg("DOCNOGRP")
                      divgrp = rsg("DIVGRP")
                  End If
                  Set Rs = New Recordset
                  Rs.Open "Select ISNULL(max(LAST_NO),0) from ig_doccontrol where divcode='" & Divcode & "' and  DOC_TYPE='I' and DOC_REF='" & txtfields(5).Text & "' AND DOCNOGRP=" & DocNoGrp & " AND YEAR_NO='" & Right(Year(yfdate), 2) & "'", DB
    
                  docno = YearNo & Padl(CStr(Rs(0) + 1), 6, "0")
                  txtfields(1).Text = docno
                  
                  Set rsgg = New Recordset
                  rsgg.Open "SELECT isnull(CEX_LASTNO,0)""CEX_LASTNO"",ISNULL(CEXNOGRP,0)""CEXNOGRP"",isnull(divgrp,'')divgrp FROM IG_DOCCONTROL WHERE DOC_REF='" & txtfields(5).Text & "' AND DOC_TYPE='I' AND DIVCODE='" & Divcode & "' AND YEAR_NO='" & Right(yfdate, 2) & "'", DB, adOpenStatic
                  
                  If rsgg.RecordCount > 0 Then
                      If rsgg(1) = 0 Then
                            txtfields(9).Text = txtfields(5).Text
                            txtfields(8).Text = txtfields(1).Text
                      Else
                            txtfields(9).Text = txtfields(5).Text
                            CExInvoiceNo = YearNo & Padl(CStr(rsgg(0) + 1), 6, "0")
                            txtfields(8).Text = CExInvoiceNo ' DocNoGrp
                      End If
                  Else
                      txtfields(9).Text = txtfields(5).Text
                  End If
End Sub

