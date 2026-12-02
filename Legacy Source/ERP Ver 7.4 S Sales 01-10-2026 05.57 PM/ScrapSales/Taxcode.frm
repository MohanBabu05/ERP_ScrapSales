VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL[1].OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{93E07915-5FBB-11D5-87AB-00C0A8562C82}#1.0#0"; "KSLDESC.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form Taxcode 
   Caption         =   "Tax"
   ClientHeight    =   7380
   ClientLeft      =   120
   ClientTop       =   750
   ClientWidth     =   9570
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   Moveable        =   0   'False
   ScaleHeight     =   7380
   ScaleWidth      =   9570
   WindowState     =   2  'Maximized
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   105
      Top             =   6315
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Frame Buttonframe 
      Height          =   705
      Left            =   0
      TabIndex        =   45
      Top             =   -105
      Width           =   11850
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   13
         Left            =   4725
         Picture         =   "Taxcode.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   58
         ToolTipText     =   "Crystal (Ctrl Y)"
         Top             =   150
         Width           =   510
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Taxcode.frx":0442
         Height          =   550
         Index           =   8
         Left            =   3120
         Picture         =   "Taxcode.frx":088C
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Last Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Cancel          =   -1  'True
         CausesValidation=   0   'False
         DownPicture     =   "Taxcode.frx":0BEE
         Height          =   550
         Index           =   10
         Left            =   4170
         Picture         =   "Taxcode.frx":0EF8
         Style           =   1  'Graphical
         TabIndex        =   28
         ToolTipText     =   "Cancel "
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Taxcode.frx":1274
         Height          =   550
         Index           =   9
         Left            =   3645
         Picture         =   "Taxcode.frx":157E
         Style           =   1  'Graphical
         TabIndex        =   20
         ToolTipText     =   "Save"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Taxcode.frx":1920
         Height          =   550
         Index           =   11
         Left            =   5220
         Picture         =   "Taxcode.frx":1D6A
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "Exit"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Taxcode.frx":20FF
         Height          =   550
         Index           =   7
         Left            =   2595
         Picture         =   "Taxcode.frx":2549
         Style           =   1  'Graphical
         TabIndex        =   26
         ToolTipText     =   "Previous Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   550
         Index           =   3
         Left            =   7440
         Picture         =   "Taxcode.frx":2899
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "List"
         Top             =   120
         Visible         =   0   'False
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Taxcode.frx":2C30
         Height          =   550
         Index           =   1
         Left            =   570
         Picture         =   "Taxcode.frx":2F3A
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Modify"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Taxcode.frx":32B4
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
         Picture         =   "Taxcode.frx":35BE
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Delete"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Taxcode.frx":395A
         Height          =   550
         Index           =   5
         Left            =   1545
         Picture         =   "Taxcode.frx":3DA4
         Style           =   1  'Graphical
         TabIndex        =   24
         ToolTipText     =   "First Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Taxcode.frx":4109
         Height          =   550
         Index           =   0
         Left            =   45
         Picture         =   "Taxcode.frx":4413
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Add"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Taxcode.frx":47A6
         Height          =   550
         Index           =   6
         Left            =   2070
         Picture         =   "Taxcode.frx":4BF0
         Style           =   1  'Graphical
         TabIndex        =   25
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
         ForeColor       =   &H80000002&
         Height          =   255
         Left            =   6975
         TabIndex        =   47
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
         ForeColor       =   &H80000002&
         Height          =   255
         Left            =   8505
         TabIndex        =   46
         Top             =   255
         Width           =   630
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4935
      Left            =   1185
      TabIndex        =   30
      Top             =   1875
      Width           =   7695
      _ExtentX        =   13573
      _ExtentY        =   8705
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   "                                    "
      TabPicture(0)   =   "Taxcode.frx":4F3D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame Frame1 
         Height          =   4740
         Left            =   105
         TabIndex        =   34
         Top             =   90
         Width           =   7455
         Begin VB.TextBox txtFields 
            DataField       =   "SGST_GLCODE"
            Height          =   330
            Index           =   17
            Left            =   1400
            MaxLength       =   6
            TabIndex        =   13
            Top             =   2955
            Width           =   1155
         End
         Begin VB.TextBox txtFields 
            BackColor       =   &H00E0E0E0&
            Height          =   330
            Index           =   16
            Left            =   2600
            Locked          =   -1  'True
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   2955
            Width           =   4335
         End
         Begin VB.TextBox txtFields 
            BackColor       =   &H00E0E0E0&
            Height          =   330
            Index           =   15
            Left            =   2600
            Locked          =   -1  'True
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   3390
            Width           =   4335
         End
         Begin VB.TextBox txtFields 
            DataField       =   "IGST_GLCODE"
            Height          =   330
            Index           =   14
            Left            =   1400
            MaxLength       =   6
            TabIndex        =   15
            Top             =   3390
            Width           =   1155
         End
         Begin VB.TextBox txtFields 
            DataField       =   "CGST_GLCODE"
            Height          =   330
            Index           =   13
            Left            =   1400
            TabIndex        =   11
            Top             =   2520
            Width           =   1155
         End
         Begin VB.TextBox txtFields 
            BackColor       =   &H00E0E0E0&
            Height          =   330
            Index           =   12
            Left            =   2600
            Locked          =   -1  'True
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   2520
            Width           =   4335
         End
         Begin VB.Frame FraEffdate 
            Caption         =   "Effective"
            Enabled         =   0   'False
            Height          =   705
            Left            =   1260
            TabIndex        =   53
            Top             =   3855
            Width           =   5625
            Begin MSMask.MaskEdBox MaskEdBox1 
               DataField       =   "DueDate"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   3
               EndProperty
               Height          =   360
               Index           =   0
               Left            =   1200
               TabIndex        =   18
               Top             =   225
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   635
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
            Begin MSMask.MaskEdBox MaskEdBox1 
               DataField       =   "DueDate"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   3
               EndProperty
               Height          =   360
               Index           =   1
               Left            =   3780
               TabIndex        =   19
               Top             =   225
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   635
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
               Height          =   360
               Left            =   1170
               TabIndex        =   55
               Top             =   210
               Width           =   1605
               _ExtentX        =   2831
               _ExtentY        =   635
               _Version        =   393216
               Format          =   144244737
               CurrentDate     =   39850
            End
            Begin MSComCtl2.DTPicker DTPicker2 
               Height          =   360
               Left            =   3765
               TabIndex        =   56
               Top             =   210
               Width           =   1605
               _ExtentX        =   2831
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
               Format          =   144244737
               CurrentDate     =   39850
            End
            Begin VB.Label Label2 
               Caption         =   "From Date"
               Height          =   270
               Left            =   135
               TabIndex        =   57
               Top             =   280
               Width           =   840
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "To Date"
               Height          =   195
               Left            =   2880
               TabIndex        =   54
               Top             =   280
               Width           =   585
            End
         End
         Begin VB.TextBox txtFields 
            BackColor       =   &H00E0E0E0&
            Height          =   330
            Index           =   11
            Left            =   2600
            Locked          =   -1  'True
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   2003
            Width           =   4335
         End
         Begin VB.Frame Frame2 
            Caption         =   "ITC Exclude"
            Height          =   495
            Left            =   2775
            TabIndex        =   51
            Top             =   1440
            Width           =   4095
            Begin VB.OptionButton Option1 
               Caption         =   "Yes"
               Height          =   195
               Left            =   480
               TabIndex        =   8
               Top             =   210
               Value           =   -1  'True
               Width           =   1215
            End
            Begin VB.OptionButton Option2 
               Caption         =   "No"
               Height          =   195
               Left            =   2400
               TabIndex        =   52
               Top             =   210
               Width           =   1335
            End
         End
         Begin VB.ComboBox Combo1 
            DataField       =   "taxstatus"
            Height          =   315
            ItemData        =   "Taxcode.frx":4F59
            Left            =   4320
            List            =   "Taxcode.frx":4F63
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   690
            Width           =   1215
         End
         Begin VB.TextBox txtFields 
            DataField       =   "itcglcode"
            Height          =   330
            Index           =   10
            Left            =   1400
            TabIndex        =   9
            Top             =   2003
            Width           =   1155
         End
         Begin VB.TextBox txtFields 
            DataField       =   "ITCPER"
            Height          =   330
            Index           =   9
            Left            =   1400
            TabIndex        =   7
            Top             =   1566
            Width           =   1155
         End
         Begin VB.TextBox txtFields 
            DataField       =   "SC_SL"
            Height          =   330
            Index           =   7
            Left            =   1305
            MaxLength       =   6
            TabIndex        =   16
            Top             =   6840
            Width           =   1155
         End
         Begin VB.TextBox txtFields 
            BackColor       =   &H00E0E0E0&
            Height          =   330
            Index           =   8
            Left            =   2535
            Locked          =   -1  'True
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   6840
            Width           =   4335
         End
         Begin VB.TextBox txtFields 
            BackColor       =   &H00E0E0E0&
            Height          =   330
            Index           =   6
            Left            =   2535
            Locked          =   -1  'True
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   6405
            Width           =   4335
         End
         Begin VB.TextBox txtFields 
            BackColor       =   &H00FFFFFF&
            DataField       =   "DESCRIPTION"
            Height          =   330
            Index           =   1
            Left            =   2200
            MaxLength       =   25
            TabIndex        =   2
            Top             =   255
            Width           =   4845
         End
         Begin VB.TextBox txtFields 
            DataField       =   "SC_PER"
            Height          =   330
            Index           =   4
            Left            =   4320
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1129
            Width           =   1215
         End
         Begin VB.TextBox txtFields 
            DataField       =   "ST_SL"
            Height          =   330
            Index           =   5
            Left            =   1305
            MaxLength       =   6
            TabIndex        =   12
            Top             =   6405
            Width           =   1155
         End
         Begin VB.TextBox txtFields 
            DataField       =   "ST_PER"
            BeginProperty DataFormat 
               Type            =   0
               Format          =   "0.00%"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
            Height          =   330
            Index           =   3
            Left            =   1400
            TabIndex        =   5
            Top             =   1129
            Width           =   1155
         End
         Begin VB.TextBox txtFields 
            DataField       =   "ABBR"
            Height          =   330
            Index           =   2
            Left            =   1400
            MaxLength       =   5
            TabIndex        =   3
            Top             =   692
            Width           =   1155
         End
         Begin VB.TextBox txtFields 
            DataField       =   "TAX_CODE"
            Height          =   330
            Index           =   0
            Left            =   1400
            MaxLength       =   3
            TabIndex        =   1
            Top             =   255
            Width           =   675
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   14
            Left            =   4200
            TabIndex        =   67
            Top             =   720
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   13
            Left            =   1200
            TabIndex        =   66
            Top             =   720
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "*"
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   12
            Left            =   960
            TabIndex        =   65
            Top             =   240
            Width           =   60
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "SGST GLCode"
            Height          =   195
            Index           =   11
            Left            =   240
            TabIndex        =   61
            Top             =   2955
            Width           =   1065
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "IGST GLCode"
            Height          =   195
            Index           =   10
            Left            =   240
            TabIndex        =   60
            Top             =   3405
            Width           =   1005
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "CGST GLCode"
            Height          =   195
            Index           =   9
            Left            =   240
            TabIndex        =   59
            Top             =   2520
            Width           =   1065
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Status of the Tax% "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   8
            Left            =   2760
            TabIndex        =   50
            Top             =   750
            Width           =   1380
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "ITC GLCode"
            Height          =   195
            Index           =   7
            Left            =   240
            TabIndex        =   49
            Top             =   2070
            Width           =   885
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "ITC %"
            Height          =   195
            Index           =   6
            Left            =   240
            TabIndex        =   48
            ToolTipText     =   "Input Tax Credit %"
            Top             =   1634
            Width           =   420
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "SC GLCode"
            Height          =   195
            Index           =   5
            Left            =   240
            TabIndex        =   40
            Top             =   6915
            Width           =   840
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "ST GLCode"
            Height          =   195
            Index           =   4
            Left            =   240
            TabIndex        =   39
            Top             =   6465
            Width           =   840
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Surcharge %"
            Height          =   195
            Index           =   3
            Left            =   2760
            TabIndex        =   38
            Top             =   1197
            Width           =   900
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tax %"
            Height          =   195
            Index           =   2
            Left            =   240
            TabIndex        =   37
            Top             =   1197
            Width           =   435
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Abbreviation"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   240
            TabIndex        =   36
            Top             =   765
            Width           =   885
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tax Code"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   35
            Top             =   330
            Width           =   690
         End
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   41
      Top             =   7080
      Width           =   9570
      _ExtentX        =   16880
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
            Object.Width           =   15875
            MinWidth        =   15875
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
   Begin VB.Frame Frame3 
      Height          =   4710
      Left            =   1125
      TabIndex        =   31
      Top             =   1335
      Visible         =   0   'False
      Width           =   7800
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "Taxcode.frx":4F70
         Height          =   660
         Left            =   2385
         Picture         =   "Taxcode.frx":5356
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   3915
         Width           =   1185
      End
      Begin VB.CommandButton lovcancel 
         Caption         =   "&Cancel"
         DownPicture     =   "Taxcode.frx":571C
         Height          =   660
         Left            =   4050
         Picture         =   "Taxcode.frx":5AFE
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   3915
         Width           =   1185
      End
      Begin KSLDESCOCX.Ksldesc Ksldesc1 
         Height          =   3285
         Left            =   375
         TabIndex        =   42
         Top             =   570
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   5794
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
         TabIndex        =   43
         Top             =   120
         Width           =   7725
      End
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tax  "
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
      Left            =   1065
      TabIndex        =   44
      Top             =   1005
      Width           =   630
   End
End
Attribute VB_Name = "Taxcode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim WithEvents shiftRS As Recordset
Attribute shiftRS.VB_VarHelpID = -1
Dim DB As Connection
Dim Opt As String
Dim Rs, rs1 As New Recordset
Dim rsCommand1 As New Recordset
Dim rep As Report.ReportView
Dim ADOSECONDARYRS As New Recordset
Dim a As Integer
Dim startno As Integer
Public tabIndex As Integer
Dim serialNo As Integer
Dim docno As String
Dim lanum As Integer
Dim FLG As String

Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
 intervalMinutes = 0
On Error Resume Next
If Not (adoPrimaryRS.EOF Or adoPrimaryRS.BOF) Then
If adoPrimaryRS.RecordCount > 0 Then
 If Table_Exists("fa_glmas") = True Then
            Set Rs = New Recordset
            Rs.Open "SELECT GLHEAD FROM FA_GLMAS WHERE GLCODE='" & adoPrimaryRS("ST_SL") & "'", DB, adOpenDynamic, adLockOptimistic
            If Rs.RecordCount > 0 Then
            txtfields(6).Text = Rs("glhead")
            End If
    Else
            txtfields(6).Text = ""
    End If
     
    If Not IsNull(adoPrimaryRS("SC_SL")) Then
        Set Rs = New Recordset
        
            Rs.Open "SELECT GLHEAD FROM FA_GLMAS WHERE GLCODE='" & adoPrimaryRS("SC_SL") & "'", DB, adOpenDynamic, adLockOptimistic
            If Rs.RecordCount > 0 Then
                txtfields(8).Text = Rs("glhead")
            End If
            Else
                txtfields(8).Text = ""
            End If
    End If
     If Not IsNull(adoPrimaryRS("itcglcode")) Then
        Set Rs = New Recordset
        
            Rs.Open "SELECT GLHEAD FROM FA_GLMAS WHERE GLCODE='" & adoPrimaryRS("itcglcode") & "'", DB, adOpenDynamic, adLockOptimistic
            If Rs.RecordCount > 0 Then
                txtfields(11).Text = Rs("glhead")
            End If
            Else
                txtfields(11).Text = ""
            End If
   
End If
If adoPrimaryRS.EOF = False And adoPrimaryRS.BOF = False Then
    If Not IsNull(adoPrimaryRS("taxstatus")) Then
        If adoPrimaryRS("taxstatus") = "Y" Then
            Combo1.ListIndex = 0
        Else
            Combo1.ListIndex = 1
        End If
    Else
        Combo1.Text = ""
    End If
End If
If adoPrimaryRS.EOF = False And adoPrimaryRS.BOF = False Then
    If Not IsNull(adoPrimaryRS("itctaxstatus")) Then
        If adoPrimaryRS("itctaxstatus") = "Y" Then
            Option1.value = True
        Else
            Option2.value = True
        End If
    Else
        Option2.value = True
    End If
End If

If adoPrimaryRS.EOF = False And adoPrimaryRS.BOF = False Then
    If Not IsNull(adoPrimaryRS("EffFromDt")) Then
        MaskEdBox1(0).Text = Format(adoPrimaryRS("EffFromDt"), "DD/MM/YYYY")
        DTPicker2.Enabled = True
        MaskEdBox1(1).Enabled = True
    Else
        MaskEdBox1(0).Text = "__/__/____"
        DTPicker2.Enabled = False
        MaskEdBox1(1).Enabled = False
    End If
    
    If Not IsNull(adoPrimaryRS("EffToDate")) Then
        MaskEdBox1(1).Text = Format(adoPrimaryRS("EfftoDate"), "DD/MM/YYYY")
        DTPicker1.Enabled = False
        MaskEdBox1(0).Enabled = False
    Else
        MaskEdBox1(1).Text = "__/__/____"
    End If
    
End If

        Set rs1 = New Recordset
        rs1.Open "select count(*) from ig_param where FA_LINK='Y' and TAX_TRANSFER='%'", DB, adOpenStatic
        If rs1(0) = 0 Then
             txtfields(5).Enabled = False
             txtfields(6).Enabled = False
             txtfields(7).Enabled = False
             txtfields(8).Enabled = False
        Else
             txtfields(5).Enabled = True
             txtfields(6).Enabled = True
             txtfields(7).Enabled = True
             txtfields(8).Enabled = True
        End If
        
If adoPrimaryRS.RecordCount = 0 Then
        stbar.Panels(2).Text = "No Records Found"
  End If
If Opt <> "add" Then
    stbar.Panels(2).Text = "Record " & CStr(adoPrimaryRS.AbsolutePosition) & " / " & CStr(adoPrimaryRS.RecordCount)
End If

End Sub

Private Sub BUTTON_Click(Index As Integer)
 intervalMinutes = 0
Select Case Index
  Case 0
            ' Addition
             Opt = "add"
             FraEffdate.Enabled = True
             desc.Caption = "Addition"
             stbar.Panels(2).Text = "Addition"
             SSTab1.Enabled = True
             Screen.MousePointer = vbHourglass
             DB.BeginTrans
             Set adoPrimaryRS = New Recordset
             adoPrimaryRS.Open "select tax_code,description,abbr,st_per,sc_per,st_sl,sc_sl,entdate,user_id,ITCPER,ITCGLCODE,TAXSTATUS,ItctaxStatus,EfffromDt,EfftoDate,CGST_GLCODE,SGST_GLCODE,IGST_GLCODE from ig_tax  where 1=2", DB, adOpenStatic, adLockOptimistic
             Call bindcontls
             adoPrimaryRS.AddNew
             Call ENABLCONTLS
             Call adddelmod(BUTTON)
             Screen.MousePointer = vbArrow
             txtfields(0).SetFocus
             txtfields(8).Text = ""
             txtfields(7).Text = ""
             FLG = "n"
             txtfields(6).Locked = True
             txtfields(8).Locked = True

          
 Case 1
            ' Modification
              If Record_Exists("IG_TAX") = False Then Exit Sub
              Opt = "mod"
              FraEffdate.Enabled = True
              MaskEdBox1(1).Enabled = True
              DTPicker2.Enabled = True
              
              SSTab1.Enabled = True
              desc.Caption = "Modification"
              stbar.Panels(2).Text = "Modification"
              Screen.MousePointer = 11
              DB.BeginTrans
              LookUp.clear = True
              LookUp.query = "select Distinct Tax_Code ""Tax Code"",Description from IG_Tax"
              Screen.MousePointer = 0
              LookUp.DefCol = "Description"
              LookUp.ALIGN = "1000,3000"
              LookUp.Caption = "Tax Listing"
              LookUp.Show vbModal
              If LookUp.Cancel = False Then
                  Buttonframe.Visible = True
                  txtfields(0).Text = LookUp.Fields(0)
                  txtfields(1).Text = LookUp.Fields(1)
                   Set adoPrimaryRS = New Recordset
                   adoPrimaryRS.Open "select tax_code,description,abbr,st_per,entdate,user_id,sc_per,st_sl,sc_sl,ITCPER,ITCGLCODE,TAXSTATUS,ItctaxStatus,EfffromDt,EfftoDate,CGST_GLCODE,SGST_GLCODE,IGST_GLCODE from ig_tax where tax_code ='" & LookUp.Fields(0) & "'", DB, adOpenStatic, adLockOptimistic
                   Call bindcontls
                   
                    Set rsglhead = New Recordset
                    rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("CGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
                    If rsglhead.RecordCount > 0 Then
                       txtfields(12).Text = rsglhead("glhead")
                    End If
                    
                    Set rsglhead = New Recordset
                    rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("SGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
                    
                    If rsglhead.RecordCount > 0 Then
                       txtfields(16).Text = rsglhead("glhead")
                    End If
                    
                    Set rsglhead = New Recordset
                    rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("IGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
                    If rsglhead.RecordCount > 0 Then
                       txtfields(15).Text = rsglhead("glhead")
                    End If
                   
                   Call ENABLCONTLS
                   stbar.Panels(2).Text = "Modification"
                   txtfields(0).Locked = True
                   txtfields(6).Locked = True
                   txtfields(8).Locked = True
                   txtfields(0).SetFocus
                   Frame3.Visible = False
              Else
                  BUTTON_Click (10)
                  Buttonframe.Visible = True
              End If
              txtfields(0).Locked = True
              stbar.Panels(2).Text = "Select Taxcode  from the List"
              Call adddelmod(BUTTON)
              Call ENABLCONTLS
              Screen.MousePointer = 0
              FLG = "n"
  Case 2
             'Deletion
              If Record_Exists("IG_TAX") = False Then Exit Sub
              Opt = "del"
              desc.Caption = "Deletion"
              DB.BeginTrans
              LookUp.clear = True
              LookUp.query = "select Distinct Tax_Code ""TaxCode"",Description from IG_Tax"
              LookUp.DefCol = "Description"
              LookUp.ALIGN = "1000,3000"
              LookUp.Caption = "Tax Listing"
              LookUp.Show vbModal
              If LookUp.Cancel = False Then
                   Buttonframe.Visible = True
                   txtfields(0).Text = LookUp.Fields(0)
                   txtfields(1).Text = LookUp.Fields(1)
                   Set adoPrimaryRS = New Recordset
                   adoPrimaryRS.Open "select tax_code,description,abbr,st_per,sc_per,st_sl,sc_sl,ITCPER,ITCGLCODE,TAXSTATUS,ItctaxStatus,CGST_GLCODE,SGST_GLCODE,IGST_GLCODE from ig_tax where LTRIM(tax_code) ='" & LookUp.Fields(0) & "'", DB, adOpenStatic, adLockOptimistic
                   Call bindcontls
                   
                    Set rsglhead = New Recordset
                    rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("CGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
                    If rsglhead.RecordCount > 0 Then
                       txtfields(12).Text = rsglhead("glhead")
                    Else
                        txtfields(12).Text = ""
                    End If
                    
                    Set rsglhead = New Recordset
                    rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("SGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
                    
                    If rsglhead.RecordCount > 0 Then
                       txtfields(16).Text = rsglhead("glhead")
                    Else
                        txtfields(16).Text = ""
                    End If
                    
                    Set rsglhead = New Recordset
                    rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("IGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
                    If rsglhead.RecordCount > 0 Then
                       txtfields(15).Text = rsglhead("glhead")
                    Else
                        txtfields(15).Text = ""
                    End If
                   
                   
                   Call ENABLCONTLS
                   stbar.Panels(2).Text = "Deletion"
                   Frame3.Visible = False
              Else
                  BUTTON_Click (10)
                  Buttonframe.Visible = True
              End If
            
              stbar.Panels(2).Text = "Select Taxcode  from the List"
              Call adddelmod(BUTTON)
              Call ENABLCONTLS
              Screen.MousePointer = 0
            
              
 Case 3
            'Listing
            If Record_Exists("IG_TAX") = False Then Exit Sub
            Set Rs = New Recordset
            Rs.Open "select tax_code 'TaxCode',description'Description',abbr'Abbreviation',isnull(st_per,0) 'SalesTax%',isnull(sc_per,0)'Surcharge%',isnull(st_sl,'')'ST slcode',isnull(sc_sl,'')'SC Slcode',isnull(ITCPER,0) as itcper,isnull(ITCGLCODE,0) as itcglcode,case when isnull(TAXSTATUS,'')='Y' then 'Yes' else 'No' end as Taxstatus,ItctaxStatus from ig_tax  order by tax_code", DB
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
            Close
'            Open "c:\tax.txt" For Output As #a
            Open KALFOLDERDATA & "\tax.TXT" For Output As #a
            
            Call header(pg, co)
            For I = 1 To Rs.RecordCount
                Print #a, Space(5) + Padr(CStr(Rs(0)), 5, " ") & Padr(CStr(Rs(1)), 20, " ") & Padr(CStr(Rs(2)), 6, " ") & Space(2) & Padr(CStr(Rs("Taxstatus")), 3, " ") & Space(2) & Padl(CStr(Format(Rs(3), "#0.00")), 10, " ") & Padl(CStr(Format(Rs(4), "#0.00")), 7, " ") & Padl(INF(Rs("itcper"), 2), 7, " ") & Space(2) & Padr(CStr(Rs(5)), 10, " ") & Padr(CStr(Rs(6)), 10, " ") & Padr(Rs("itcglcode"), 10, " ")
                c = c + 1
                    If c > 60 Then
                        Print #a, Chr(12)
                        pg = pg + 1
                        c = 0
                        Call header(pg, co)
                    End If
                Rs.MoveNext
            Next
            Print #a, Space(5) + String(89, "-")
            Print #a, Chr(12)
            Close #a
            a = FreeFile
            Call KALBATPROCESS("tax")
            
'            Open "c:\tax.bat" For Output As #a
'            Print #a, "cd\"
'            Print #a, "c:"
'            Print #a, "cd\"
'            Print #a, "type tax.txt > prn"
'            Close #a
'            rep.txtfile = "c:\tax.txt"
'            rep.Batfile = "c:\tax.bat"

Case 13
'Crystal Print
    Dim clsCryRpttax As New clsCrystal

  Set clsCryRpttax.cryRept = Cry_setup_tax 'Cry_setup_tax
  clsCryRpttax.CrystalPrint
                
  CrystalReport1.Reset
  CrystalReport1.Connect = connectstring
  CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"

  
  CrystalReport1.ParameterFields(0) = "@DivCode;" & divcode & ""
  
  CrystalReport1.WindowShowPrintSetupBtn = True
  CrystalReport1.WindowShowSearchBtn = True
  CrystalReport1.WindowState = crptMaximized
  SendKeys "{ENTER}"
  CrystalReport1.Action = 1
  CrystalReport1.PrinterCopies = 1
  Screen.MousePointer = 0

  Case 5
       'First
       
       desc.Caption = "Query"
        On Error GoTo GoFirstError
        adoPrimaryRS.MoveFirst
        stbar.Panels(2).Text = "First Record"
        Call FIR(BUTTON)
        
        'Code added on 14-06-2019'
        Set rsglhead = New Recordset
        rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("CGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
        If rsglhead.RecordCount > 0 Then
           txtfields(12).Text = rsglhead("glhead")
        Else
            txtfields(12).Text = ""
        End If
        
        Set rsglhead = New Recordset
        rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("SGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
        
        If rsglhead.RecordCount > 0 Then
           txtfields(16).Text = rsglhead("glhead")
        Else
            txtfields(16).Text = ""
        End If
        
        Set rsglhead = New Recordset
        rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("IGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
        If rsglhead.RecordCount > 0 Then
           txtfields(15).Text = rsglhead("glhead")
        Else
            txtfields(15).Text = ""
        End If
        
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
'            stbar.Panels(2).Text = "Record  " & adoprimaryrs.AbsolutePosition & " of " & adoprimaryrs.RecordCount
            
          Call NEX(BUTTON)
            BUTTON(5).Enabled = True
            BUTTON(7).Enabled = True
            BUTTON(6).Enabled = True
            BUTTON(8).Enabled = True
            
            'Code added on 14-06-2019'
             Set rsglhead = New Recordset
            rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("CGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
            If rsglhead.RecordCount > 0 Then
               txtfields(12).Text = rsglhead("glhead")
            Else
                txtfields(12).Text = ""
            End If
            
            Set rsglhead = New Recordset
            rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("SGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
            
            If rsglhead.RecordCount > 0 Then
               txtfields(16).Text = rsglhead("glhead")
            Else
                txtfields(16).Text = ""
            End If
            
            Set rsglhead = New Recordset
            rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("IGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
            If rsglhead.RecordCount > 0 Then
               txtfields(15).Text = rsglhead("glhead")
            Else
                txtfields(15).Text = ""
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
            'MsgBox " No Records Found", vbCritical, head
        End If
        
Case 7
        'Previous
       
        desc.Caption = "Query"
        Call disablcontls
        On Error GoTo GoPrevError
        If Not adoPrimaryRS.BOF Then
            adoPrimaryRS.MovePrevious
'            stbar.Panels(2).Text = "Record  " & adoprimaryrs.AbsolutePosition & " of " & adoprimaryrs.RecordCount
        Call NEX(BUTTON)
            
            BUTTON(5).Enabled = True
            BUTTON(7).Enabled = True
            BUTTON(6).Enabled = True
            BUTTON(8).Enabled = True
            
            'Code added on 14-06-2019'
            Set rsglhead = New Recordset
            rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("CGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
            If rsglhead.RecordCount > 0 Then
               txtfields(12).Text = rsglhead("glhead")
            Else
                txtfields(12).Text = ""
            End If
            
            Set rsglhead = New Recordset
            rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("SGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
            
            If rsglhead.RecordCount > 0 Then
               txtfields(16).Text = rsglhead("glhead")
            Else
                txtfields(16).Text = ""
            End If
            
            Set rsglhead = New Recordset
            rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("IGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
            If rsglhead.RecordCount > 0 Then
               txtfields(15).Text = rsglhead("glhead")
            Else
                txtfields(15).Text = ""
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
            'MsgBox " No Records Found", vbCritical, head
        End If
        
        
Case 8
       
        desc.Caption = "Query"
        Call disablcontls
        On Error GoTo GoLastError
        adoPrimaryRS.MoveLast
        stbar.Panels(2).Text = "Last Record"
        Call las(BUTTON)
        
        'Code added on 14-06-2019'
        Set rsglhead = New Recordset
        rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("CGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
        If rsglhead.RecordCount > 0 Then
           txtfields(12).Text = rsglhead("glhead")
        Else
            txtfields(12).Text = ""
        End If
        
        Set rsglhead = New Recordset
        rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("SGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
        
        If rsglhead.RecordCount > 0 Then
           txtfields(16).Text = rsglhead("glhead")
        Else
            txtfields(16).Text = ""
        End If
        
        Set rsglhead = New Recordset
        rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("IGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
        If rsglhead.RecordCount > 0 Then
           txtfields(15).Text = rsglhead("glhead")
        Else
            txtfields(15).Text = ""
        End If
        
        Exit Sub
GoLastError:
        If err = 3021 Then
            MsgBox " No Records Found", vbCritical, head
        End If

  Case 9
       'Save
        Screen.MousePointer = 11
        If Opt = "add" Or Opt = "mod" Then
            If Trim(txtfields(0).Text) = "" Then
                   MsgBox "Taxcode can not be empty", vbInformation, head
                   txtfields(0).SetFocus
                   Screen.MousePointer = 0
            Exit Sub
            ElseIf Trim(txtfields(1).Text) = "" Then
                   MsgBox "Description can not be empty", vbInformation, head
                   txtfields(1).SetFocus
                   Screen.MousePointer = 0
            Exit Sub
            ElseIf Trim(txtfields(2).Text) = "" Then
                   MsgBox "Abbreviation can not be empty", vbInformation, head
                   txtfields(2).SetFocus
                   Screen.MousePointer = 0
            Exit Sub
            ElseIf Trim(txtfields(3).Text) = "" Then
                   MsgBox "Sales Tax percentage can not be empty", vbInformation, head
                   txtfields(3).SetFocus
                   Screen.MousePointer = 0
            Exit Sub
            End If
            If Option1.value = False And Option2.value = False Then
                MsgBox "Select the ITC Exclude Yes/No", vbInformation, head
                Exit Sub
            End If
            If Combo1.Text = "" Then
                MsgBox "Status of the Tax % cannot be Empty", vbInformation, head
                Combo1.SetFocus
                Screen.MousePointer = 0
                Exit Sub
            End If
'            If Val(txtFields(4).Text) > "" Then
'                    MsgBox "Surcharge percentage can not be empty", vbInformation, head
'                    txtFields(4).SetFocus
'                    Screen.MousePointer = 0
'                    Exit Sub
'             End If
            If Val(txtfields(9).Text) > Val(txtfields(3).Text) Then
                    MsgBox "Input Tax Credit % cannot be Greater than the Tax % ", vbInformation, head
                    'txtFields(9).Text = ""
                    txtfields(9).SetFocus
                    Cancel = True
                    Exit Sub
                End If
        End If
        If Opt = "add" Then
            adoPrimaryRS("entdate") = Format(Date, "yyyy-mm-dd")
            adoPrimaryRS("user_id") = usrid
            adoPrimaryRS("sc_per") = Val(txtfields(4).Text)
            adoPrimaryRS("taxstatus") = Left(Combo1.Text, 1)
            adoPrimaryRS("EfffromDt") = IIf(MaskEdBox1(0).Text = "__/__/____", Null, MaskEdBox1(0).Text)
            adoPrimaryRS("EfftoDate") = IIf(MaskEdBox1(1).Text = "__/__/____", Null, MaskEdBox1(1).Text)
            
            'Code added on 14-06-2019
            adoPrimaryRS("CGST_GLCODE") = txtfields(13).Text
            adoPrimaryRS("SGST_GLCODE") = txtfields(17).Text
            adoPrimaryRS("IGST_GLCODE") = txtfields(14).Text
            
            If Option1.value = True Then
                adoPrimaryRS("itctaxstatus") = "Y"
            Else
                adoPrimaryRS("itctaxstatus") = "N"
            End If
        ' Log details updation 06-11-2019 by mariyaiya
       DB.Execute "insert into logpo_setup (Trans_UserId,Trans_date,Trans_Name,Trans_Mod,Trans_IPADD,Trans_Host,moduleno,username,DIVCODE,taxcode,texper,itcper,Cgstcode,sgstcode,igstcode,itcode,stcode,sccode) values ('" & uid & "','" & Format(Now, "YYYY-MM-DD HH:MM:SS") & "','TAX','ADD','" & LocalIP & "','" & LocalHost & "','" & ModuleNo & "','" & UserName & "','" & divcode & "','" & txtfields(0).Text & "'," & Val(txtfields(3).Text) & "," & Val(txtfields(9).Text) & ",'" & txtfields(13).Text & "','" & txtfields(17).Text & "','" & txtfields(14).Text & "','" & txtfields(10).Text & "','" & txtfields(5).Text & "','" & txtfields(7).Text & "')"
        
            
            adoPrimaryRS.UpdateBatch adAffectAllChapters
            DB.CommitTrans
            Screen.MousePointer = 0
            stbar.Panels(2).Text = "Record Saved Successfully"
            MsgBox "Record Saved Successfully", vbInformation, head
            Call QUERY_MODE
            'BUTTON(0).SetFocus
            Exit Sub
         End If
         If Opt = "mod" Then
                adoPrimaryRS("entdate") = Format(Date, "yyyy-mm-dd")
                adoPrimaryRS("user_id") = usrid
                adoPrimaryRS("sc_per") = Val(txtfields(4).Text)
                adoPrimaryRS("taxstatus") = Left(Combo1.Text, 1)
                If Option1.value = True Then
                  adoPrimaryRS("itctaxstatus") = "Y"
                Else
                  adoPrimaryRS("itctaxstatus") = "N"
                End If

                'Code added on 14-06-2019
                adoPrimaryRS("CGST_GLCODE") = txtfields(13).Text
                adoPrimaryRS("SGST_GLCODE") = txtfields(17).Text
                adoPrimaryRS("IGST_GLCODE") = txtfields(14).Text
                        ' Log details updation 06-11-2019 by mariyaiya
       DB.Execute "insert into logpo_setup (Trans_UserId,Trans_date,Trans_Name,Trans_Mod,Trans_IPADD,Trans_Host,moduleno,username,DIVCODE,taxcode,texper,itcper,Cgstcode,sgstcode,igstcode,itcode,stcode,sccode) values ('" & uid & "','" & Format(Now, "YYYY-MM-DD HH:MM:SS") & "','TAX','MODIFY','" & LocalIP & "','" & LocalHost & "','" & ModuleNo & "','" & UserName & "','" & divcode & "','" & txtfields(0).Text & "'," & Val(txtfields(3).Text) & "," & Val(txtfields(9).Text) & ",'" & txtfields(13).Text & "','" & txtfields(17).Text & "','" & txtfields(14).Text & "','" & txtfields(10).Text & "','" & txtfields(5).Text & "','" & txtfields(7).Text & "')"
        
                adoPrimaryRS.UpdateBatch adAffectAllChapters
                DB.CommitTrans
                Screen.MousePointer = 0
                stbar.Panels(2).Text = "Record Saved Successfully"
                MsgBox " Record Modified Successfully", vbInformation, head
                Call QUERY_MODE
                Screen.MousePointer = vbArrow
                BUTTON(0).SetFocus
                Exit Sub
        End If
        If Opt = "del" Then
             On Error GoTo delerr
             Screen.MousePointer = 0
                Set delrs = New Recordset
                delrs.Open "select COUNT(*) from Po_OrdL  where Tax_Code='" & txtfields(0).Text & "'", DB
                If delrs(0) > 0 Then
                   MsgBox "This Category cannot be deleted since it have dependencies", vbInformation, head
                   Call BUTTON_Click(10)
                   Exit Sub
                Else
                    If MsgBox("Are you sure you want to delete this record?", vbYesNo, head) = vbYes Then
                        DB.Execute "delete from ig_tax where LTRIM(tax_code)='" & Trim(txtfields(0).Text) & "'"
                                ' Log details updation 06-11-2019 by mariyaiya
       DB.Execute "insert into logpo_setup (Trans_UserId,Trans_date,Trans_Name,Trans_Mod,Trans_IPADD,Trans_Host,moduleno,username,DIVCODE,taxcode,texper,itcper,Cgstcode,sgstcode,igstcode,itcode,stcode,sccode) values ('" & uid & "','" & Format(Now, "YYYY-MM-DD HH:MM:SS") & "','TAX','DELETE','" & LocalIP & "','" & LocalHost & "','" & ModuleNo & "','" & UserName & "','" & divcode & "','" & txtfields(0).Text & "'," & Val(txtfields(3).Text) & "," & Val(txtfields(9).Text) & ",'" & txtfields(13).Text & "','" & txtfields(17).Text & "','" & txtfields(14).Text & "','" & txtfields(10).Text & "','" & txtfields(5).Text & "','" & txtfields(7).Text & "')"
        
                        DB.CommitTrans
                        MsgBox " Record Deleted Successfully", vbInformation, head
                        Call QUERY_MODE
                        Screen.MousePointer = vbArrow
                        BUTTON(0).SetFocus
                        Exit Sub
                    Else
                        Call BUTTON_Click(10)
                        Exit Sub
                    End If
               End If
        End If
        
delerr:
    
    If err = -2147217900 Then
        MsgBox "This Tax code can not be deleted as dependencies exist", vbInformation, head
        DB.RollbackTrans
        Opt = " "
        Call QUERY_MODE
        Screen.MousePointer = 0
        BUTTON(0).SetFocus
        Exit Sub
      End If
Case 10
          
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
        Call cancl(BUTTON, GSNO)
        Screen.MousePointer = 0
 Case 11
        
        Unload Me
End Select

End Sub


Private Sub Combo1_Change()
 intervalMinutes = 0
End Sub

Private Sub DTPicker1_CloseUp()
     intervalMinutes = 0
    MaskEdBox1(0).Text = DTPicker1.value
    MaskEdBox1(0).SetFocus
End Sub
Private Sub DTPicker2_CloseUp()
     intervalMinutes = 0
    MaskEdBox1(1).Text = DTPicker2.value
    MaskEdBox1(1).SetFocus
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

On Error GoTo Form_KeyDown_Error

    If KeyCode = vbKeyA And Shift = 2 Then
        If BUTTON(0).Enabled = True Then
            Call BUTTON_Click(0)    ''Add
        End If
    ElseIf KeyCode = vbKeyM And Shift = 2 Then
       If BUTTON(1).Enabled = True Then
            Call BUTTON_Click(1)    ''Modify
       End If
    ElseIf KeyCode = vbKeyD And Shift = 2 Then
        If BUTTON(2).Enabled = True Then
            Call BUTTON_Click(2)    ''Delete
        End If
    ElseIf KeyCode = vbKeyL And Shift = 2 Then
        If BUTTON(3).Enabled = True Then
            Call BUTTON_Click(3)    ''List
        End If
    'ElseIf KeyCode = vbKeyF And Shift = 2 Then
    '    If BUTTON(4).Enabled = True Then
    '        Call BUTTON_Click(4)    ''Find
    '    End If
    ElseIf KeyCode = vbKeyLeft And Shift = 2 Then
        If BUTTON(5).Enabled = True Then
            Call BUTTON_Click(5)    ''First
        End If
    ElseIf KeyCode = vbKeyDown And Shift = 2 Then
        If BUTTON(6).Enabled = True Then
            Call BUTTON_Click(6)    ''Next
        End If
    ElseIf KeyCode = vbKeyUp And Shift = 2 Then
        If BUTTON(7).Enabled = True Then
            Call BUTTON_Click(7)    ''Previous
        End If
    ElseIf KeyCode = vbKeyRight And Shift = 2 Then
        If BUTTON(8).Enabled = True Then
            Call BUTTON_Click(8)    ''Last
        End If
    ElseIf KeyCode = vbKeyS And Shift = 2 Then
        If BUTTON(9).Enabled = True Then
            Call BUTTON_Click(9)    ''Save
        End If
    ElseIf KeyCode = vbKeyBack And Shift = 2 Then
        If BUTTON(10).Enabled = True Then
            Call BUTTON_Click(10)    ''Cancel
        End If
    ElseIf KeyCode = vbKeyQ And Shift = 2 Then
        If BUTTON(11).Enabled = True Then
            Call BUTTON_Click(11)   ''Exit
        End If
    End If


Exit Sub
Form_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_KeyDown of Form TaxCode", vbInformation, head
End Sub

Private Sub Form_Load()
        Call ToolTip
        Set DB = New Connection
        DB.CursorLocation = adUseClient
        DB.Open connectstring
        DATLAB.Caption = pdate
        Opt = "qry"
        stbar.Panels(1).Text = head
        Call QUERY_MODE
        SSTab1.Enabled = False
        DTPicker1.MaxDate = pdate
        DTPicker1.value = pdate
        DTPicker2.MinDate = pdate
         intervalMinutes = 0
           Dim c As Control
On Error Resume Next
 
For Each c In Me.Controls
    c.Font.Name = "tahoma"
   ' c.Font.Size = 12
Next

End Sub
Private Sub ToolTip()
    BUTTON(0).ToolTipText = "Add (Ctrl A)"
    BUTTON(1).ToolTipText = "Modify (Ctrl M)"
    BUTTON(2).ToolTipText = "Delete (Ctrl D)"
    BUTTON(3).ToolTipText = "List (Ctrl L)"
''    BUTTON(4).ToolTipText = "Find (Ctrl F)"
    BUTTON(5).ToolTipText = "First Record (Ctrl Left)"
    BUTTON(6).ToolTipText = "Next Record (Ctrl Down)"
    BUTTON(7).ToolTipText = "Previous Record (Ctrl Up)"
    BUTTON(8).ToolTipText = "Last Record (Ctrl Right)"
    BUTTON(9).ToolTipText = "Save (Ctrl S)"
    BUTTON(10).ToolTipText = "Cancel (Ctrl Backspace)"
    BUTTON(11).ToolTipText = "Exit (Ctrl Q)"
'    BUTTON(12).ToolTipText = "Print (Ctrl P)"
'    BUTTON(13).ToolTipText = "Crystal (Ctrl Y)"
End Sub
Public Sub QUERY_MODE()

        Opt = " "
        Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "select tax_code,description,abbr,st_per,sc_per,st_sl,sc_sl,ITCPER,ITCGLCODE,TAXSTATUS,ItctaxStatus,EffFromDt,EffToDate,CGST_GLCODE,SGST_GLCODE,IGST_GLCODE from ig_tax   order by entdate desc", DB, adOpenStatic, adLockOptimistic
         If adoPrimaryRS.RecordCount = 0 Then
            MsgBox "No Records Found", vbInformation, head
         End If
         ''Call NEWFORM(BUTTON, 41)
         Call NEWFORM(BUTTON, GSNO)
         Call bindcontls
         Dim rsglhead As New Recordset
         
         Set rsglhead = New Recordset
         rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("CGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
         If rsglhead.RecordCount > 0 Then
            txtfields(12).Text = rsglhead("glhead")
         Else
            txtfields(12).Text = ""
         End If
         
         Set rsglhead = New Recordset
         rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("SGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
         
         If rsglhead.RecordCount > 0 Then
            txtfields(16).Text = rsglhead("glhead")
         Else
            txtfields(16).Text = ""
         End If
         
         Set rsglhead = New Recordset
         rsglhead.Open "select Distinct GlCode,GlHead from Fa_GlMas where glcode='" & adoPrimaryRS("IGST_GLCODE") & "'", DB, adOpenStatic, adLockOptimistic
         If rsglhead.RecordCount > 0 Then
            txtfields(15).Text = rsglhead("glhead")
         Else
            txtfields(15).Text = ""
         End If
         
         desc.Caption = "Query"
         Buttonframe.Enabled = True
         If adoPrimaryRS.RecordCount = 0 Then
                BUTTON(5).Enabled = False
                BUTTON(6).Enabled = False
                BUTTON(7).Enabled = False
                BUTTON(9).Enabled = False
                BUTTON(8).Enabled = False
                
        Else
            BUTTON(5).Enabled = True
            BUTTON(6).Enabled = True
            BUTTON(7).Enabled = True
            BUTTON(8).Enabled = True
            BUTTON(9).Enabled = False
            BUTTON(10).Enabled = False
            BUTTON(11).Enabled = True
        End If
        
        
        'Call query(BUTTON)
        Call disablcontls
        SSTab1.Enabled = False
        stbar.Panels(2).Text = "Total Records : " & adoPrimaryRS.RecordCount
        
End Sub

Public Sub bindcontls()
    On Error Resume Next
        Dim c As TextBox
       For Each c In Me.txtfields
          Set c.DataSource = adoPrimaryRS
       Next
End Sub

Public Sub disablcontls()
On Error Resume Next
Dim c As TextBox
        For Each c In Me.Controls
               c.Locked = True
        
        Next
End Sub
Public Sub ENABLCONTLS()
   Frame1.Enabled = True
    Dim c As TextBox
        For Each c In Me.txtfields
           c.Locked = False
        
    Next
    End Sub

Private Sub Form_Resize()
On Error Resume Next
stbar.Panels(2).Width = Me.Width - Val(stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)

End Sub

Private Sub Form_Unload(Cancel As Integer)
 intervalMinutes = 0
End Sub

Private Sub lovcancel_Click()
     intervalMinutes = 0
        stbar.Panels(2).Text = ""
        Buttonframe.Enabled = True
        Frame3.Visible = False
        SSTab1.Visible = True
        DB.RollbackTrans
        Call QUERY_MODE
        BUTTON(0).SetFocus
        If Opt <> "" Then
        stbar.Panels(2).Text = "Total Records : " & adoPrimaryRS.RecordCount
        End If
        
End Sub
Private Sub lovok_Click()
     intervalMinutes = 0
    On Error Resume Next
    Buttonframe.Enabled = True
    SSTab1.Visible = True
   If (Opt = "mod") And (Ksldesc1.listfield1 <> "glcode") Then
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select tax_code,description,abbr,st_per,entdate,user_id,sc_per,st_sl,sc_sl,ITCPER,ITCGLCODE,TAXSTATUS,ItctaxStatus from ig_tax where tax_code ='" & Ksldesc1.Code & "'", DB, adOpenStatic, adLockOptimistic
        Call bindcontls
        Call ENABLCONTLS
        stbar.Panels(2).Text = "Modification"
        txtfields(0).Locked = True
        txtfields(6).Locked = True
        txtfields(8).Locked = True
        txtfields(1).SetFocus
        Frame3.Visible = False
   End If
   If Opt = "del" Then
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select tax_code,description,abbr,st_per,sc_per,st_sl,sc_sl,ITCPER,ITCGLCODE,TAXSTATUS,ItctaxStatus,CGST_GLCODE,SGST_GLCODE,IGST_GLCODE from ig_tax where LTRIM(tax_code) ='" & Ksldesc1.Code & "'", DB, adOpenStatic, adLockOptimistic
        Call bindcontls
        Call ENABLCONTLS
        stbar.Panels(2).Text = "Deletion"
        Frame3.Visible = False
        BUTTON(9).SetFocus
    End If
    If (Opt = "add" Or Opt = "mod") And Ksldesc1.listfield1 = "glcode" Then
            txtfields(tabIndex).Text = Trim(Ksldesc1.Code)
            txtfields(tabIndex + 1).Text = Trim(Ksldesc1.Description)
            txtfields(tabIndex + 1).SetFocus
            FLG = "n"
            Frame3.Visible = False
    End If
    
End Sub


Private Sub MaskEdBox1_GotFocus(Index As Integer)
    intervalMinutes = 0
   '"stbar.Panels(2).Text
End Sub

Private Sub MaskEdBox1_LostFocus(Index As Integer)
 intervalMinutes = 0
Select Case Index
Case 0
    If MaskEdBox1(0).Text <> "__/__/____" Then
        If Not IsDate(MaskEdBox1(0).Text) Then
            MsgBox "Please enter the valid Date", vbInformation, head
            MaskEdBox1(0).Text = pdate
            MaskEdBox1(0).SetFocus
            Exit Sub
        ElseIf CDate(MaskEdBox1(0).Text) > pdate Then
            MsgBox "Effective from Date must be equal to or earlier processing Date", vbInformation, head
            MaskEdBox1(0).Text = pdate
            MaskEdBox1(0).SetFocus
            Exit Sub
        End If
    End If
Case 1
    If MaskEdBox1(1).Text <> "__/__/____" Then
        If Not IsDate(MaskEdBox1(1).Text) Then
            MsgBox "Please enter the valid Date", vbInformation, head
            MaskEdBox1(1).Text = pdate
            MaskEdBox1(1).SetFocus
            Exit Sub
        ElseIf CDate(MaskEdBox1(1).Text) < MaskEdBox1(0).Text Then
            MsgBox "Effective To Date must be after the From Date", vbInformation, head
            MaskEdBox1(1).SetFocus
            MaskEdBox1(1).Text = "__/__/____"
            Exit Sub
        ElseIf CDate(MaskEdBox1(1).Text) > yldate Then
            MsgBox "Please enter valid date", vbInformation, head
            MaskEdBox1(1).SetFocus
            MaskEdBox1(1).Text = "__/__/____"
            Exit Sub
        End If
    End If
End Select
End Sub

Private Sub Option1_Click()
 intervalMinutes = 0
End Sub

Private Sub Option2_Click()
 intervalMinutes = 0
End Sub

Private Sub SSTab1_DblClick()
 intervalMinutes = 0
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
 intervalMinutes = 0
If Opt = "add" Or Opt = "mod" Then
    
    Select Case Index
        Case 0
                stbar.Panels(2).Text = "Taxcode can be a maximum of 3 character"
        Case 1
                stbar.Panels(2).Text = "Description can be a maximum of 25 character"
        Case 2
                stbar.Panels(2).Text = "Abbreviation can be a maximum of 5 character"
        Case 3
                stbar.Panels(2).Text = "Sales tax percentage can be a maximum of 2 integers and 2 decimals "
        Case 4
                stbar.Panels(2).Text = "Surchage percentage can be a maximum of 2 integers and 2 decimals"
        Case 5
                stbar.Panels(2).Text = "Supplier code can be a maximum of 6 character"
        Case 7
                stbar.Panels(2).Text = "Supplier Name can be a maximum of 6 character"
        Case 9
                stbar.Panels(2).Text = "Sales ITC percentage can be a maximum of 2 integers and 2 decimals "
    End Select
    txtfields(Index).BackColor = &HC0FFC0 'PINK
End If
End Sub

Private Sub txtfields_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
 intervalMinutes = 0
If KeyCode = 13 Then
    SendKeys " {tab} "
End If
End Sub

Private Sub txtfields_LostFocus(Index As Integer)
 intervalMinutes = 0
If Opt = "add" Or Opt = "mod" Then
    Select Case Index
        Case 0 To 2
               txtfields(Index).Text = UCase(txtfields(Index).Text)
        Case 7
               txtfields(Index).Text = UCase(txtfields(Index).Text)
    End Select
    txtfields(Index).BackColor = &H80000005 'WHITE
End If
End Sub

Private Sub TXTFIELDS_KeyPress(Index As Integer, KeyAscii As Integer)
 intervalMinutes = 0
Select Case Index
    Case 0
        Call ToAlphanumNoSp(txtfields(Index), 3, KeyAscii)
    Case 1
      If (KeyAscii >= 97 And KeyAscii <= 122) Then
        ElseIf Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
             KeyAscii = 32 Or KeyAscii = 37 Or KeyAscii = 46 Or (KeyAscii >= 48 And KeyAscii <= 57) And KeyAscii <= 57) Then
             KeyAscii = 0
        End If
        If Len(txtfields(Index)) = 25 And KeyAscii <> 8 And KeyAscii <> 9 Then
           KeyAscii = 0
        End If
       Call ToUpCase(txtfields(Index), KeyAscii)
    Case 2
        Call ToAlphanumNoSp(txtfields(Index), 5, KeyAscii)
        Call ToUpCase(txtfields(Index), KeyAscii)
    Case 3, 4, 9
        Call ToNum(txtfields(Index), 2, KeyAscii, 2)
        Call ToUpCase(txtfields(Index), KeyAscii)
    Case 5, 7, 10
        Call ToAlphanumNoSp(txtfields(Index), 6, KeyAscii)
        Call ToUpCase(txtfields(Index), KeyAscii)
End Select

End Sub
Private Sub txtFields_Validate(Index As Integer, Cancel As Boolean)
 intervalMinutes = 0
If FLG = "n" Then
If Opt = "add" Or Opt = "mod" Then
    Select Case Index
    
        Case 0
                    If Opt = "add" Then
                    Set Rs = New Recordset
                    Rs.Open "select count(*) from ig_tax where tax_code='" & Trim(txtfields(0).Text) & "'", DB
                    If Rs(0) > 0 Then
                        MsgBox "This taxcode already defined", vbInformation, head
                        Screen.MousePointer = 0
                        txtfields(0).Text = ""
                        Cancel = True
                        Exit Sub
                    End If
                    End If
        Case 9
                If Val(txtfields(9).Text) > Val(txtfields(3).Text) Then
                    MsgBox "Input Tax Credit % cannot be Greater than the Tax % ", vbInformation, head
                    'txtFields(9).Text = ""
                    txtfields(9).SetFocus
                    Cancel = True
                    Exit Sub
                End If
    
       Case 5, 7, 10, 13, 14, 17
'                If Table_Exists("fa_glmas") = True Then
'                    Set rs = New Recordset
'                    rs.Open "SELECT COUNT(*) FROM  fa_glmas WHERE glcode='" & Trim(txtFields(Index).Text) & "'", db, adOpenDynamic, adLockBatchOptimistic
'                        If rs(0) = 0 Then
'                            Frame3.Visible = True
'                            Frame3.ZOrder
'                            Buttonframe.Enabled = False
'                            listlb.Caption = "Taxcode  Listing"
'                            Ksldesc1.conn = connectstring
'                            Ksldesc1.Table = "FA_GLMAS"
'                            Ksldesc1.listfield1 = "glcode"
'                            Ksldesc1.listfield2 = "glhead"
'                            tabIndex = Index
'                            flg = "y"
'                            stbar.Panels(2).Text = "Select Taxcode from the list"
'                            Ksldesc1.SetFocus
'                        Else
'                            Set rs1 = New Recordset
'                            rs1.Open "SELECT GLHEAD FROM FA_GLMAS WHERE GLCODE='" & txtFields(Index).Text & "'", db, adOpenDynamic, adLockBatchOptimistic
'                            txtFields(Index + 1) = rs1("GLHEAD")
'                        End If
'                     End If
                If Record_Exists("Fa_glmas", "Please Define Taxcode in Glmast") = False Then Exit Sub
                LookUp.clear = True
                LookUp.query = "select Distinct GlCode,GlHead from Fa_GlMas"
                LookUp.DefCol = "GlHead"
                LookUp.ALIGN = "1500,7500"
                LookUp.Caption = "TaxCode Listing"
                LookUp.Show vbModal
                If LookUp.Cancel = False Then
                    If Index = 10 Then
                        txtfields(10).Text = LookUp.Fields(0)
                        txtfields(11).Text = LookUp.Fields(1)
                    ElseIf Index = 5 Then
                        txtfields(5).Text = LookUp.Fields(0)
                        txtfields(6).Text = LookUp.Fields(1)
                    ElseIf Index = 7 Then
                        txtfields(7).Text = LookUp.Fields(0)
                        txtfields(8).Text = LookUp.Fields(1)
                    ElseIf Index = 13 Then
                        txtfields(13).Text = LookUp.Fields(0)
                        txtfields(12).Text = LookUp.Fields(1)
                    ElseIf Index = 14 Then
                        txtfields(14).Text = LookUp.Fields(0)
                        txtfields(15).Text = LookUp.Fields(1)
                    ElseIf Index = 17 Then
                        txtfields(17).Text = LookUp.Fields(0)
                        txtfields(16).Text = LookUp.Fields(1)
                    End If
                Else
                    BUTTON(9).SetFocus
                End If
                                
 End Select
End If

If Opt = "add" Or Opt = "mod" Then

    Select Case Index
            Case 0
                    If Trim(txtfields(0).Text) = "" Then
                        MsgBox "Taxcode cannot be empty ", vbInformation, head
                        txtfields(0).Text = ""
                        Cancel = True
                    End If

            Case 1
                   If Trim(txtfields(1).Text) = "" Then
                        MsgBox "Description cannot be empty", vbInformation, head
                        txtfields(1).Text = ""
                        Cancel = True
                    End If
            Case 2
                   If Trim(txtfields(2).Text) = "" Then
                        MsgBox "Abbriviation cannot be empty", vbInformation, head
                        txtfields(2).Text = ""
                        Cancel = True
                    End If
            Case 3
                   If Trim(txtfields(3).Text) = "" Then
                        MsgBox "SalesTax Percentage cannot be empty", vbInformation, head
                        txtfields(3).Text = 0
                        Cancel = True
                    End If
'                    If Trim(txtFields(3).Text) <> "" Then
'                    If CInt(Trim(txtFields(3).Text)) <= 0 Then
'                        MsgBox "SalesTax % cannot be  zero", vbInformation, head
'                        txtFields(3).Text = ""
'                        Cancel = True
''                    ElseIf CInt(txtfields(3).Text) > 99.99 Then
''                        MsgBox "Tax Percenteage Cannot be grater than 99.99", vbInformation, head
''                        txtfields(3).Text = ""
''                        Cancel = True
'                    End If
                    'End If
                    
            Case 4
'                   If Val(txtFields(4).Text) > 0 Then
'                        MsgBox "Sales surchage cannot be empty", vbInformation, head
'                        txtFields(4).Text = 0
'                        Cancel = True
'                    End If
'                    If Trim(txtFields(4).Text) <> "" Then
'                    If Val(txtFields(4).Text) <= 0 Then
'                        MsgBox "Salessurcharge % cannot be  zero", vbInformation, head
'                        txtFields(4).Text = ""
'                        Cancel = True
''                    ElseIf CInt(txtfields(4).Text) > 99.99 Then
''                        MsgBox "Salessurchage Percenteage Cannot be grater than 99.99", vbInformation, head
''                        txtfields(4).Text = ""
''                        Cancel = True
'                    End If
                   ' End If
        End Select
End If

End If

If Opt = "add" Or Opt = "mod" Then
    If (txtfields(5).Enabled = False) And (txtfields(7).Enabled = False) Then
       ' BUTTON(9).SetFocus
    End If
End If

If Opt = "add" Or Opt = "mod" Then
If Index = 8 Then
    'BUTTON(9).SetFocus
End If
End If


End Sub


Public Sub header(pg As Integer, c As Integer)
'    Close #a
'Open "c:\unit.txt" For Output As #a
            Dim Str As String
            Print #a,
            Print #a, CENTRE(divname, 89, " ")
            'Space(20) + Space(Round((89 - 2 * Len(divname)) / 2)) + Chr(14) + divname + Space(2) + Chr(14) + Space(Round((89 - 2 * Len(divname)) / 2))
            Print #a, Space(89)
            Str = Format(CStr(pdate), "dd/mm/yy") + Space(2)
'            Print #a, Space(5) + "Taxcode Listing" + Space(53) + STR + "Pg.No :" + Space(1) + CStr(pg)
            Print #a, Space(5) + "Taxcode List" + Space(56) + Str + "Pg.No :" + Space(1) + CStr(pg)
          
'            Set RS = New Recordset
'            RS.Open "select tax_code 'TaxCode',description'Description',abbr'Abbreviation',st_per 'SalesTax%',sc_per'Surcharge%',isnull(st_sl,' ')'ST slcode',isnull(sc_sl,' ')'SC Slcode',ITCPER,ITCGLCODE,TAXSTATUS from ig_tax  order by tax_code", db
'                If RS.BOF Then
'                    MsgBox "No records found for this month", vbInformation, head
'                    Close #a
'                    Exit Sub
'                End If
            Print #a, Space(5) + String(89, "-")
            Print #a, Space(5) + "Tax  Description         Abbr    Status     Tax%    SC%   ITC%  ST GLCode SC GLCode ITC GL"
            Print #a, Space(5) + String(89, "-")

'Open "c:\unit.txt" For Output As #a
'          Print #a,
'          Print #a, Space(10) + Space(Round((120 - 2 * Len(divname)) / 2)) + Chr(14) + divname + Space(Round((89 - 2 * Len(divname)) / 2))
'          Print #a, Space(120)
'          STR = CStr(pdate) + Space(2)
'          Print #a, "Unit Listing" + Space(87) + STR + "Pg.No :" + Space(1) + CStr(pg)

End Sub


