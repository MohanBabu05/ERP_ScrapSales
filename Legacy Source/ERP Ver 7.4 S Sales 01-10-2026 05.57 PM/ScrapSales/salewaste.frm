VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CFC4C9B4-8AE8-11D3-A1A8-008048DB5FA9}#1.1#0"; "listacx.ocx"
Begin VB.Form salewaste 
   Caption         =   "Saleable Waste"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   WindowState     =   2  'Maximized
   Begin VB.Frame Buttonframe 
      Height          =   645
      Left            =   -15
      TabIndex        =   27
      Top             =   -120
      Width           =   11850
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "salewaste.frx":0000
         Height          =   510
         Index           =   8
         Left            =   3727
         Picture         =   "salewaste.frx":044A
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Last Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         CausesValidation=   0   'False
         DownPicture     =   "salewaste.frx":07AC
         Height          =   510
         Index           =   10
         Left            =   4770
         Picture         =   "salewaste.frx":0AB6
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Cancel "
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "salewaste.frx":0E32
         Height          =   510
         Index           =   9
         Left            =   4245
         Picture         =   "salewaste.frx":113C
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Save"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "salewaste.frx":14DE
         Height          =   510
         Index           =   11
         Left            =   5295
         Picture         =   "salewaste.frx":1928
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Exit"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "salewaste.frx":1CBD
         Height          =   510
         Index           =   7
         Left            =   3201
         Picture         =   "salewaste.frx":2107
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Previous Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   3
         Left            =   1623
         Picture         =   "salewaste.frx":2457
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "List"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "salewaste.frx":27EE
         Height          =   510
         Index           =   1
         Left            =   571
         Picture         =   "salewaste.frx":2AF8
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Modify"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "salewaste.frx":2E72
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
         Left            =   1097
         Picture         =   "salewaste.frx":317C
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Delete"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "salewaste.frx":3518
         Height          =   510
         Index           =   5
         Left            =   2149
         Picture         =   "salewaste.frx":3962
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "First Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "salewaste.frx":3CC7
         Height          =   510
         Index           =   0
         Left            =   45
         Picture         =   "salewaste.frx":3FD1
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Add"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "salewaste.frx":4364
         Height          =   510
         Index           =   6
         Left            =   2675
         Picture         =   "salewaste.frx":47AE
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
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   6195
         TabIndex        =   29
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
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   7725
         TabIndex        =   28
         Top             =   255
         Width           =   630
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   34
      Top             =   2895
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
            TextSave        =   "11/12/2008"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "12:04 PM"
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
      Height          =   3735
      Left            =   1110
      TabIndex        =   35
      Top             =   1575
      Width           =   6825
      _ExtentX        =   12039
      _ExtentY        =   6588
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   "         "
      TabPicture(0)   =   "salewaste.frx":4AFB
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame Frame1 
         Height          =   3480
         Left            =   180
         TabIndex        =   36
         Top             =   75
         Width           =   6510
         Begin VB.TextBox txtfields 
            CausesValidation=   0   'False
            DataField       =   "tariffhead"
            Height          =   285
            Index           =   3
            Left            =   4950
            MaxLength       =   10
            TabIndex        =   17
            Top             =   1305
            Width           =   1305
         End
         Begin VB.TextBox txtfields 
            DataField       =   "description"
            Height          =   285
            Index           =   2
            Left            =   1380
            MaxLength       =   50
            TabIndex        =   13
            Top             =   615
            Width           =   4860
         End
         Begin VB.ComboBox Combo5 
            DataField       =   "rg1"
            Height          =   315
            ItemData        =   "salewaste.frx":4B17
            Left            =   4950
            List            =   "salewaste.frx":4B21
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   930
            Width           =   1320
         End
         Begin VB.ComboBox Combo4 
            DataField       =   "uom"
            Height          =   315
            ItemData        =   "salewaste.frx":4B32
            Left            =   1380
            List            =   "salewaste.frx":4B3C
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   1305
            Width           =   1155
         End
         Begin VB.TextBox txtfields 
            DataField       =   "short_code"
            Height          =   285
            Index           =   13
            Left            =   1380
            MaxLength       =   14
            TabIndex        =   14
            Top             =   945
            Width           =   2580
         End
         Begin VB.TextBox txtfields 
            Height          =   285
            Index           =   18
            Left            =   2070
            MaxLength       =   35
            TabIndex        =   26
            Top             =   2670
            Width           =   4170
         End
         Begin VB.TextBox txtfields 
            Height          =   285
            Index           =   17
            Left            =   2100
            MaxLength       =   35
            TabIndex        =   25
            Top             =   2325
            Width           =   4170
         End
         Begin VB.TextBox txtfields 
            Height          =   285
            Index           =   16
            Left            =   2100
            MaxLength       =   35
            TabIndex        =   24
            Top             =   1995
            Width           =   4170
         End
         Begin VB.TextBox txtfields 
            DataField       =   "ctax_code"
            Height          =   285
            Index           =   14
            Left            =   1380
            MaxLength       =   3
            TabIndex        =   20
            Top             =   2325
            Width           =   660
         End
         Begin VB.TextBox txtfields 
            DataField       =   "Product_type"
            Height          =   285
            Index           =   4
            Left            =   1380
            MaxLength       =   2
            TabIndex        =   18
            Top             =   1665
            Width           =   660
         End
         Begin VB.TextBox txtfields 
            Height          =   285
            Index           =   5
            Left            =   2070
            MaxLength       =   35
            TabIndex        =   23
            Top             =   1665
            Width           =   4170
         End
         Begin VB.TextBox txtfields 
            DataField       =   "ltax_code"
            Height          =   285
            Index           =   8
            Left            =   1380
            MaxLength       =   3
            TabIndex        =   19
            Top             =   1995
            Width           =   660
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            DataField       =   "pack_wt"
            Height          =   285
            Index           =   10
            Left            =   1380
            MaxLength       =   6
            TabIndex        =   22
            Top             =   3000
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.TextBox txtfields 
            DataField       =   "pack_type"
            Height          =   285
            Index           =   12
            Left            =   1380
            MaxLength       =   1
            TabIndex        =   21
            Top             =   2655
            Width           =   660
         End
         Begin VB.TextBox txtfields 
            Height          =   285
            Index           =   1
            Left            =   1665
            TabIndex        =   12
            Top             =   285
            Width           =   615
         End
         Begin VB.TextBox txtfields 
            Height          =   285
            Index           =   0
            Left            =   1380
            TabIndex        =   11
            Top             =   285
            Width           =   300
         End
         Begin VB.TextBox txtfields 
            DataField       =   "product_code"
            Height          =   285
            Index           =   15
            Left            =   1380
            MaxLength       =   6
            TabIndex        =   37
            Top             =   285
            Visible         =   0   'False
            Width           =   795
         End
         Begin VB.Label Label3 
            Caption         =   "Tariff Head"
            Height          =   285
            Left            =   4050
            TabIndex        =   49
            Top             =   1350
            Width           =   1275
         End
         Begin VB.Label Label2 
            Caption         =   "UOM"
            Height          =   255
            Index           =   8
            Left            =   255
            TabIndex        =   47
            Top             =   1380
            Width           =   525
         End
         Begin VB.Label Label2 
            Caption         =   "Short Code"
            Height          =   330
            Index           =   14
            Left            =   240
            TabIndex        =   46
            Top             =   990
            Width           =   990
         End
         Begin VB.Label Label2 
            Caption         =   "Rg1 Count"
            Height          =   330
            Index           =   10
            Left            =   4065
            TabIndex        =   45
            Top             =   1020
            Width           =   765
         End
         Begin VB.Label Label2 
            Caption         =   "CST %"
            Height          =   330
            Index           =   13
            Left            =   240
            TabIndex        =   44
            Top             =   2370
            Width           =   750
         End
         Begin VB.Label Label2 
            Caption         =   "Waste Code"
            Height          =   330
            Index           =   0
            Left            =   240
            TabIndex        =   43
            Top             =   315
            Width           =   960
         End
         Begin VB.Label Label2 
            Caption         =   "Description"
            Height          =   330
            Index           =   1
            Left            =   240
            TabIndex        =   42
            Top             =   645
            Width           =   1185
         End
         Begin VB.Label Label2 
            Caption         =   "Product Type"
            Height          =   330
            Index           =   5
            Left            =   240
            TabIndex        =   41
            Top             =   1680
            Width           =   1185
         End
         Begin VB.Label Label2 
            Caption         =   "LST %"
            Height          =   330
            Index           =   12
            Left            =   240
            TabIndex        =   40
            Top             =   2025
            Width           =   750
         End
         Begin VB.Label Label2 
            Caption         =   "Pack Type"
            Height          =   345
            Index           =   29
            Left            =   240
            TabIndex        =   39
            Top             =   2685
            Width           =   1185
         End
         Begin VB.Label Label2 
            Caption         =   "Pack Wt"
            Height          =   240
            Index           =   27
            Left            =   240
            TabIndex        =   38
            Top             =   3030
            Visible         =   0   'False
            Width           =   840
         End
      End
   End
   Begin VB.Frame Frame3 
      Height          =   5100
      Left            =   270
      TabIndex        =   30
      Top             =   810
      Visible         =   0   'False
      Width           =   8865
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "salewaste.frx":4B51
         Height          =   615
         Left            =   3000
         Picture         =   "salewaste.frx":4F37
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   4080
         Width           =   1185
      End
      Begin VB.CommandButton lovcancel 
         Cancel          =   -1  'True
         Caption         =   "&Cancel"
         DownPicture     =   "salewaste.frx":52FD
         Height          =   615
         Left            =   4740
         Picture         =   "salewaste.frx":56DF
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   4080
         Width           =   1185
      End
      Begin listacx.codelist ksldesc1 
         Height          =   3375
         Left            =   660
         TabIndex        =   50
         Top             =   630
         Width           =   7860
         _ExtentX        =   13864
         _ExtentY        =   5953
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
         ForeColor       =   &H80000009&
         Height          =   315
         Left            =   45
         TabIndex        =   33
         Top             =   120
         Width           =   8805
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Saleable Waste"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   345
      Left            =   1200
      TabIndex        =   48
      Top             =   1155
      Width           =   1950
   End
End
Attribute VB_Name = "salewaste"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim DB As Connection
Dim Opt As String
Dim st, st1, st2 As String
Dim ITARY() As String
Dim cou As Integer
Dim cou1, c, pg As Integer
Dim co As Integer
Dim a As Integer
Dim cont As Integer
Dim rep As Report.ReportView
Dim FLG As String
Dim Rs As Recordset
Dim Str As String
Dim pr As String
Dim g As String
Dim errflg As String

Private Sub BUTTON_Click(Index As Integer)
Select Case Index
Case 0
'addition
        Opt = "add"
        desc.Caption = "Addition"
        DB.BeginTrans
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select divcode,entdate,user_id,finishing,product_code,description,kcs,wht,product_type,ro,uom,rg1,ltax_code,ctax_code,pack_wt,pack_type,short_code,tariffhead from ig_product where divcode = '" & divcode & "' and 1=2", DB, adOpenStatic, adLockOptimistic
        Call ENABLCONTLS
        Call bindcontls
        adoPrimaryRS.AddNew
        stbar.Panels(2).Text = "Addition"
        Call adddelmod(BUTTON)
        txtfields(0).Text = "W"
        txtfields(0).Locked = True
        txtfields(15).Visible = False
        txtfields(0).Visible = True
        txtfields(1).Visible = True
        txtfields(5).Locked = True
        txtfields(16).Locked = True
        txtfields(17).Locked = True
        txtfields(18).Locked = True
        txtfields(1).SetFocus
        Combo4.Locked = False
        Combo5.Locked = False
        Combo4.Text = "K-Kgs"
        Combo5.Text = "N-No"
        txtfields(1).Text = ""
        txtfields(5).Text = ""
        txtfields(16).Text = ""
        txtfields(17).Text = ""
        txtfields(18).Text = ""
        Set Rs = New Recordset
        Rs.Open "SELECT PACK_TYPE,DESCRIPTION FROM IG_PACKTYPE WHERE DESCRIPTION LIKE 'BOR%'", DB, adOpenStatic
        If Not Rs.EOF Then
            txtfields(12).Text = Rs(0)
            txtfields(18).Text = Rs(1)
        End If
Case 1
'modification
       If Record_Exists("ig_product where product_code like 'W%'") = False Then Exit Sub
        Opt = "mod"
        desc.Caption = "Modification"
         stbar.Panels(2).Text = "Modification"
        Screen.MousePointer = 11
        SSTab1.Visible = False
        DB.BeginTrans
        Frame3.Visible = True
        Frame3.ZOrder
        Buttonframe.Enabled = False
        listlb.Caption = "Product Detail Listing"
        ksldesc1.conn = connectstring
        ksldesc1.Table = "ig_product where product_code like 'W%'"
        ksldesc1.listfield1 = "product_code"
        ksldesc1.listfield2 = "description"
        ksldesc1.SetFocus
        stbar.Panels(2).Text = "Select Product Code  from the List"
        Call adddelmod(BUTTON)
        Call ENABLCONTLS
        txtfields(5).Enabled = False
        txtfields(16).Enabled = False
        txtfields(17).Enabled = False
        txtfields(18).Enabled = False
        txtfields(15).Locked = True
        txtfields(15).Visible = True
        Screen.MousePointer = 0
         txtfields(5).Locked = True
        'Combo1.Locked = False
        'Combo2.Locked = False
        'Combo3.Locked = False
        Combo4.Locked = False
        Combo5.Locked = False
Case 2
'Deletion
    If Record_Exists("ig_product where product_code like 'W%'") = False Then Exit Sub
        Opt = "del"
        desc.Caption = "Deletion"
           stbar.Panels(2).Text = "Deletion"
        Screen.MousePointer = 11
        SSTab1.Visible = False
         Frame3.Visible = True
        Frame3.ZOrder
        Buttonframe.Enabled = False
        listlb.Caption = "Product Detail Listing"
        ksldesc1.conn = connectstring
        ksldesc1.Table = "ig_product where product_code like 'W%'"
        ksldesc1.listfield1 = "product_code"
        ksldesc1.listfield2 = "description"
        ksldesc1.SetFocus
        stbar.Panels(2).Text = "Select Product Code from the List"
        DB.BeginTrans
        Call adddelmod(BUTTON)
        Screen.MousePointer = 0



    
    Case 3
    If Record_Exists("ig_product where product_code like 'W%'") = False Then Exit Sub
    Set rep = New Report.ReportView
    a = FreeFile
    pg = 1
    co = 0
    
          Call header(pg, co)
          Set Rs = New Recordset
          Rs.Open "select isnull(a.product_code,'')product_code,isnull(a.description,'') as description,isnull(a.short_code,'') short_code,isnull(a.product_type,''),0 as st_per from ig_product a where product_code like 'W%' and  a.divcode = '" & divcode & "'", DB, adOpenStatic
          If Rs.BOF Then
          MsgBox "No records found for this month", vbInformation, head
          Close #f
          Exit Sub
          End If
          On Error Resume Next
          Print #a, Space(5); String(91, "-")
          Print #a, Space(5) + "PRODUCTCODE DESCRIPTION             SHORT CODE          PRODUCTTYPE         TAX%   "
          
          Print #a, Space(5); String(91, "-")
          For i = 1 To Rs.RecordCount
          Print #a, Space(5) + Rs(0) & Space(12 - Len(Rs(0))) + Rs(1) & Space(23 - Len(Rs(1))) + " " + Rs(2) & Space(20 - Len(Rs(2))) + Rs(3) & Space(3 - Len(Rs(3))) + Space(20 - Len(Rs(4))) + CStr(Rs(4)) + "%"
          co = co + 1
          If co > 65 Then
            pg = pg + 1
          co = 0
          Call header(pg, co)
          End If
          
          Rs.MoveNext
          Next
      
      Print #a, Space(5); String(91, "-")
      Print #a, Chr(12)
      Close #a
      Open "c:\sale.bat" For Output As #a
      Print #a, "cd\"
      Print #a, "c:"
      Print #a, "cd\"
      Print #a, "type sale.txt > prn"
    Close #a
    rep.txtfile = "c:\sale.txt"
    rep.Batfile = "c:\sale.bat"

Case 5
'first
        If Record_Exists("ig_product where product_code like 'W%'") = False Then Exit Sub
        desc.Caption = "Query"
        On Error GoTo GoFirstError
        adoPrimaryRS.MoveFirst
        stbar.Panels(2).Text = "First record"
        Call FIR(BUTTON)
        Exit Sub

GoFirstError:

'            MsgBox " No Records Found", vbInformation, head
            
Case 6
'next
       If Record_Exists("ig_product where product_code like 'W%'") = False Then Exit Sub
       desc.Caption = "Query"
        On Error GoTo GoNextError

        If Not adoPrimaryRS.EOF Then
            adoPrimaryRS.MoveNext
            stbar.Panels(2).Text = "Record No :" & adoPrimaryRS.AbsolutePosition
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
            adoPrimaryRS.MoveLast
            stbar.Panels(2).Text = "Last record"


        End If

        Exit Sub

GoNextError:

 '      MsgBox " No Records Found", vbCritical, head



Case 7
 'previous
       If Record_Exists("ig_product where product_code like 'W%'") = False Then Exit Sub
       desc.Caption = "Query"

        On Error GoTo GoPrevError

        If Not adoPrimaryRS.BOF Then

            adoPrimaryRS.MovePrevious
            stbar.Panels(2).Text = "Record No :" & adoPrimaryRS.AbsolutePosition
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

        MsgBox " No Records Found", vbCritical, head


Case 8
'last
         If Record_Exists("ig_product where product_code like 'W%'") = False Then Exit Sub
         desc.Caption = "Query"
         On Error GoTo GoLastError
         adoPrimaryRS.MoveLast
         Call las(BUTTON)
         stbar.Panels(2).Text = "Last Record"
         Exit Sub
GoLastError:
       MsgBox " No Records Found", vbCritical, head



Case 9
'Save
    If Opt = "add" Or Opt = "mod" Then
     If Trim(txtfields(2).Text) = "" Then
     MsgBox "Please enter Description", vbInformation, head
     txtfields(2).SetFocus
      Exit Sub
     
     End If
    
     If Trim(txtfields(4).Text) = "" Then
        MsgBox "Please enter Product Type", vbInformation, head
        txtfields(4).SetFocus
      Exit Sub
     End If

'        If Trim(txtfields(8).Text) = "" Then
'        MsgBox "LTAX cannot be empty", vbInformation, head
'      txtfields(8).SetFocus
'      Exit Sub
'      End If
 
'        If Trim(txtfields(14).Text) = "" Then
'        MsgBox "CTAX cannot be empty", vbInformation, head
'       txtfields(14).SetFocus
'      Exit Sub
'      End If
      
      If Trim(txtfields(10).Text) = "" Then txtfields(10).Text = 0
        'MsgBox "Pack Wt Cannot be empty", vbInformation, head
        'txtfields(10).SetFocus
      'Exit Sub
      'End If
      
       If Trim(txtfields(12).Text) = "" Then
        MsgBox "Pack Type Cannot be empty", vbInformation, head
        txtfields(2).SetFocus
      Exit Sub
      End If
      If Trim(txtfields(13).Text) = "" Then
        MsgBox "Short Code Cannot be empty", vbInformation, head
        txtfields(13).SetFocus
      Exit Sub
      End If
 
If Combo4.Text = "" Then
MsgBox "Select UOM from the List", vbInformation, head
Combo4.SetFocus
Exit Sub
End If
If Combo5.Text = "" Then
MsgBox "Select Rg1 from the List", vbInformation, head
Combo5.SetFocus
Exit Sub
End If
       Screen.MousePointer = 11

    If Opt = "add" Then
        adoPrimaryRS("entdate") = Format(Date, "yyyy-mm-dd")
        adoPrimaryRS("user_id") = usrid
        adoPrimaryRS("kcs") = "N"
        adoPrimaryRS("wht") = "N"
        adoPrimaryRS("ro") = "R"
        adoPrimaryRS("uom") = Left(Combo4.Text, 1)
        adoPrimaryRS("rg1") = Left(Combo5.Text, 1)
        adoPrimaryRS("finishing") = "CO"
'        adoPrimaryRS("ltax_code") = adoPrimaryRS("ltax_code")
'        adoPrimaryRS("ctax_code") = adoPrimaryRS("ctax_code")
        adoPrimaryRS("divcode") = divcode
        adoPrimaryRS("product_type") = txtfields(4).Text
        adoPrimaryRS("short_code") = txtfields(13).Text
        adoPrimaryRS.UpdateBatch adAffectAll
        'Set rs = New Recordset
        'rs.Open "select count(*) from ig_packnotype where packno_code='" & adoPrimaryRS("product_code") & "' and divcode='" & divcode & "'", DB, adOpenStatic
        'If rs(0) = 0 Then
         '   DB.Execute "insert into ig_packnotype(divcode,packno_code,description) values ('" & divcode & "','" & adoPrimaryRS("product_code") & "','" & adoPrimaryRS("description") & "' )"
        'End If
        DB.CommitTrans
        Screen.MousePointer = 0
        MsgBox " Record Saved Successfully", vbInformation, head
        stbar.Panels(2).Text = "Record Saved Successfully"
        Opt = " "
        Call query_mode
        BUTTON(0).SetFocus
        Exit Sub
        End If

        If Opt = "mod" Then
         adoPrimaryRS("entdate") = Format(Date, "yyyy-mm-dd")
         adoPrimaryRS("user_id") = usrid
        adoPrimaryRS("kcs") = "N"
        adoPrimaryRS("wht") = "N"
        adoPrimaryRS("ro") = "R"
        adoPrimaryRS("uom") = Left(Combo4.Text, 1)
        adoPrimaryRS("rg1") = Left(Combo5.Text, 1)
        adoPrimaryRS("finishing") = "CO"
        adoPrimaryRS.UpdateBatch adAffectAll
'        Set rs = New Recordset
'        rs.Open "select count(*) from ig_packnotype where packno_code='" & adoPrimaryRS("product_code") & "' and divcode='" & divcode & "'", db, adOpenStatic
'        If rs(0) = 0 Then
'            db.Execute "insert into ig_packnotype(divcode,packno_code,description) values ('" & divcode & "','" & adoPrimaryRS("product_code") & "','" & adoPrimaryRS("description") & "' )"
'        Else
'            db.Execute "update ig_packnotype set description='" & adoPrimaryRS("description") & "' where packno_code='" & adoPrimaryRS("product_code") & "'"
'        End If
            DB.CommitTrans
            Screen.MousePointer = 0
            MsgBox "Record Modified Successfully", vbInformation, head
            stbar.Panels(2).Text = "Record Modified Successfully"
            Opt = " "
            Call query_mode
            BUTTON(0).SetFocus
            Exit Sub

        End If
    End If

      If Opt = "del" Then
      On Error GoTo delerr
             a% = MsgBox("Do you want to delete?", vbYesNo, head)
             
             If a = 6 Then
               DB.Execute ("delete from ig_product where product_code='" & txtfields(15).Text & "'")
               DB.Execute ("delete from ig_packnotype where packno_code='" & txtfields(15).Text & "'")
                DB.CommitTrans
                Screen.MousePointer = 0
                MsgBox "Record Deleted Successfully", vbInformation, head
                stbar.Panels(2).Text = "Record Deleted Successfully"
                Opt = " "
                Call query_mode
                BUTTON(0).SetFocus
                Exit Sub
            Else
                 Screen.MousePointer = 0
                 MsgBox "Deletion cancelled", vbInformation, head
                 DB.CommitTrans
                 Opt = " "
                 Call query_mode
                 Screen.MousePointer = 0
                                
            End If
          End If
delerr:
     If err.Number = -2147217900 Then
    MsgBox "This product is in use.Cannot delete record.", vbInformation, head
        Opt = "del"
        BUTTON_Click (10)
    End If
    
    
    If CStr(Mid$(err.Description, InStr(err.Description, "ORA") + 4, 5)) = "02292" Then
        MsgBox "This product is in use.Cannot delete record.", vbInformation, head
        Opt = "del"
        BUTTON_Click (10)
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
         Call cancl(BUTTON, 4)
        Call query_mode
        BUTTON(0).SetFocus

Case 11
    'EXIT
    Reset
Unload Me
End Select
Exit Sub
End Sub
Private Sub Combo1_GotFocus()
    stbar.Panels(2).Text = "Select K,C,S,N From the Drop Down List"
End Sub
Private Sub Combo2_GotFocus()
    stbar.Panels(2).Text = "Select W,H,T,N From the Drop Down List"
End Sub
Private Sub Combo3_GotFocus()
    stbar.Panels(2).Text = "Select R,O From the Drop Down List"
End Sub
Private Sub Combo4_GotFocus()
    stbar.Panels(2).Text = "Select K,M From the Drop Down List"
End Sub
Private Sub Combo5_GotFocus()
    stbar.Panels(2).Text = "Select Y,N From the Drop Down List"
End Sub
Private Sub lovcancel_Click()
If Opt = "add" Then
If ksldesc1.listfield1 <> "product_type" Then
 '   DB.RollbackTrans
  '  Opt = " "
   ' Call query_mode
'Else
    SSTab1.Visible = True
    txtfields(4).Text = ""
    txtfields(8).SetFocus
    txtfields(5).Text = ""
End If
End If
If (Opt = "mod" Or Opt = "del") And (ksldesc1.listfield1 = "product_code") Then
    DB.RollbackTrans
    Opt = " "
    Call query_mode
End If
Frame3.Visible = False
SSTab1.Visible = True
Buttonframe.Enabled = True
End Sub

Private Sub lovok_Click()
    On Error Resume Next
    Frame3.Visible = False
    Buttonframe.Enabled = True
    SSTab1.Visible = True
    If Opt = "add" Or Opt = "mod" Or Opt = "del" Then
        Select Case ksldesc1.listfield1
        Case "product_code"
            txtfields(15).Text = ksldesc1.code
            txtfields(2).Text = ksldesc1.Description
'            txtfields(15).Locked = True
        Call query_mode
'            txtfields(15).Text = Ksldesc1.code
            txtfields(15).Locked = True
            txtfields(2).Enabled = True
            If Opt = "del" Then
            BUTTON(9).SetFocus
            End If
            If Opt = "mod" Then
                txtfields(2).SetFocus
            End If
            

        Case "product_type"
              txtfields(4).Text = ksldesc1.code
              txtfields(5).Text = ksldesc1.Description
              txtfields(8).SetFocus
        Case "tax_code"
             If FLG = "l" Then
                txtfields(8).Text = ksldesc1.code
                txtfields(16).Text = ksldesc1.Description
                FLG = ""
             txtfields(14).SetFocus
             End If
             If FLG = "c" Then
                txtfields(14).Text = ksldesc1.code
                txtfields(17).Text = ksldesc1.Description
                FLG = ""
                txtfields(12).SetFocus
             End If
          
        Case "pack_type"
            txtfields(12).Text = ksldesc1.code
            txtfields(18).Text = ksldesc1.Description
            txtfields(13).SetFocus
            'txtFields(10).SetFocus
             End Select
        End If
End Sub

Private Sub Form_Load()
  Set DB = New Connection
    DB.CursorLocation = adUseClient
    DB.Open connectstring

    desc.Caption = "query"
    DATLAB.Caption = Date
    Opt = "qry"
    stbar.Panels(1).Text = head
    Call query_mode

End Sub

Private Sub Form_Resize()
  On Error Resume Next
  'This will resize the grid whef the form is resized
 'SSTab1.Width = Me.Width - 3255
 ' SSTab1.Height = Me.Height - 2910
  stbar.Panels(2).Width = Me.Width - (stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)
   End Sub
Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub
Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    
  If Opt <> "add" Then
    stbar.Panels(2).Text = "Record " & CStr(adoPrimaryRS.AbsolutePosition) & " to " & CStr(adoPrimaryRS.RecordCount)
  
On Error GoTo err

   
     If adoPrimaryRS("uom") = "K" Then
     Combo4.Text = "K-Kgs"
       Else:
      Combo4.Text = "M-Meters"
     End If
     If adoPrimaryRS("rg1") = "Y" Then
      Combo5.Text = "Y-Yes"
       Else:
      Combo5.Text = "N-No"
     End If
     End If
   Exit Sub
err:

End Sub






Public Sub query_mode()
        If Opt = " " Or Opt = "qry" Then
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select a.product_code,a.finishing,a.description,a.kcs,a.wht,a.product_type,a.ro,a.uom,a.rg1,a.ltax_code,a.ctax_code,a.pack_wt,a.pack_type,a.short_code,tariffhead from ig_product a where a.product_code like'W%' and divcode = '" & divcode & "' order by a.product_code", DB, adOpenStatic, adLockOptimistic
        Call bindcontls
        desc.Caption = "Query"
        
        'Call NEWFORM(BUTTON, 4)
        Call NEWFORM(BUTTON, GSNO)
        Call disablcontls
        txtfields(15).Visible = True
        txtfields(0).Visible = False
        txtfields(1).Visible = False
        Combo4.Locked = True
        Combo5.Locked = True
        
        End If
        
        If Opt = "mod" Then
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select a.product_code,a.entdate,a.user_id,a.description,a.kcs,a.wht,a.product_type,a.ro,a.uom,a.rg1,a.finishing,a.ltax_code,a.ctax_code,a.pack_wt,a.pack_type,a.short_code from ig_product a where a.product_code='" & Trim(ksldesc1.code) & "' and a.divcode ='" & divcode & "'", DB, adOpenStatic, adLockBatchOptimistic
        Call bindcontls
        Call ENABLCONTLS
        txtfields(5).Enabled = False
        txtfields(16).Enabled = False
        txtfields(17).Enabled = False
        txtfields(18).Enabled = False

        txtfields(14).Locked = True
        txtfields(15).Locked = True
        txtfields(0).Visible = False
        txtfields(1).Visible = False
        txtfields(15).Visible = True
        
        End If
        
        If Opt = "del" Then
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select a.product_code,a.description,a.kcs,a.wht,a.product_type,a.ro,a.uom,a.rg1,a.finishing,a.ltax_code,a.ctax_code,a.pack_wt,a.pack_type,a.short_code,tariffhead from ig_product a where a.product_code='" & Trim(ksldesc1.code) & "' and a.divcode = '" & divcode & "'", DB, adOpenStatic, adLockBatchOptimistic
        Call bindcontls
        Call disablcontls
        Combo4.Locked = True
        Combo5.Locked = True
        txtfields(0).Visible = False
        txtfields(1).Visible = False
        txtfields(15).Visible = True
        End If
        
End Sub


Private Sub ksldesc1_GotFocus()
lovok.Default = True
End Sub

Public Sub header(pg As Integer, co As Integer)
          Close
          Open "c:\sale.txt" For Output As #a
          Print #a, Chr(18)
          Print #a, Space(10) + CENTRE(divname, 80, " ")
          Print #a, Space(120); Chr(15)
          Str = CStr(pdate) + Space(2)
          Print #a, Space(5); "Producting Listing" + Space(50) + Str + "Pg.No :" + Space(1) + CStr(pg)
End Sub


Public Sub bindcontls()
On Error Resume Next
  Dim otext As TextBox
  'Binding  the text boxes to the data source
   For Each otext In Me.txtfields
   Set otext.DataSource = adoPrimaryRS
  Next
End Sub

Public Sub ENABLCONTLS()
Dim x As TextBox
For Each x In Me.txtfields
    x.Locked = False
Next
Frame1.Enabled = True

End Sub
Public Sub disablcontls()
Dim tb As TextBox
For Each tb In Me.txtfields
    tb.Locked = True
Next
Frame1.Enabled = False
End Sub
Private Sub txtfields_Change(Index As Integer)
If Opt = " " Or Opt = "qry" Then
Select Case Index
Case 4
Set Rs = New Recordset
Rs.Open "select * from  ig_producttype where product_type='" & Trim(txtfields(4).Text) & "'", DB, adOpenDynamic, adLockOptimistic
If Rs.RecordCount > 0 Then
    If (txtfields(4).Text <> "") Then
        txtfields(4).Text = Rs(0)
        txtfields(5).Text = Rs(1)
    Else
        txtfields(4).Text = ""
        txtfields(5).Text = ""
    End If
End If
Case 8
Set Rs = New Recordset
Rs.Open "select * from  ig_tax where tax_code='" & Trim(txtfields(8).Text) & "'", DB, adOpenDynamic, adLockOptimistic
If Not Rs.EOF Then
'txtfields(8).Text = rs(0)
txtfields(16).Text = Rs(1)
Else
'        txtfields(8).Text = ""
        txtfields(16).Text = ""
End If
Case 14
Set Rs = New Recordset
Rs.Open "select * from  ig_tax where tax_code='" & Trim(txtfields(14).Text) & "'", DB, adOpenDynamic, adLockOptimistic
If (txtfields(8).Text <> "") Then
txtfields(14).Text = Rs(0)
txtfields(17).Text = Rs(1)
Else
        txtfields(14).Text = ""
        txtfields(17).Text = ""
End If
Case 12
Set Rs = New Recordset
Rs.Open "select * from  ig_packtype where pack_type='" & Trim(txtfields(12).Text) & "'", DB, adOpenDynamic, adLockOptimistic
If (txtfields(12).Text <> "") Then
txtfields(12).Text = Rs(0)
txtfields(18).Text = Rs(1)
Else
        txtfields(12).Text = ""
        txtfields(18).Text = ""
End If
End Select
End If
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
If Opt = "add" Or Opt = "mod" Then
Select Case Index
Case 1
    stbar.Panels(2).Text = "Enter Maximum of 5 Characters"
Case 2
    stbar.Panels(2).Text = "Enter Maximum of 50 Characters"
Case 3
    stbar.Panels(2).Text = "Enter Tariff Heading No"
Case 6, 9, 10
stbar.Panels(2).Text = "Enter Maximum 5 Numbers with 2 Decimals "
Case 11
stbar.Panels(2).Text = "Enter Maximum 5 Numbers with 3 Decimals "
Case 13
stbar.Panels(2).Text = "Enter Maximum of 14 Characters"
End Select
End If

If Opt = "add" Or Opt = "mod" Then
Select Case Index
Case 2
 If Opt = "add" Then
     txtfields(15).Text = txtfields(0).Text + txtfields(1).Text
    txtfields(15).Locked = True
 End If

Case 4
If Record_Exists("ig_producttype") = False Then Exit Sub
'        Screen.MousePointer = 11
''        SSTab1.Visible = False
''        Frame3.Visible = True
''        Frame3.ZOrder
''        Buttonframe.Enabled = False
''        listlb.Caption = "Product Type Listing"
''        Ksldesc1.conn = connectstring
''        Ksldesc1.Table = "ig_producttype"
''        Ksldesc1.listfield1 = "product_type"
''        Ksldesc1.listfield2 = "description"
''        Ksldesc1.SetFocus
''        stbar.Panels(2).Text = "Select Product Type from the List"
   
   
   Case 8
    If Record_Exists("ig_tax") = False Then Exit Sub
'        Screen.MousePointer = 11
'        SSTab1.Visible = False
'        FLG = "l"
'        Frame3.Visible = True
'        Frame3.ZOrder
'        Buttonframe.Enabled = False
'        listlb.Caption = "Taxcode Listing"
'        Ksldesc1.conn = connectstring
'        Ksldesc1.Table = "ig_tax"
'        Ksldesc1.listfield1 = "tax_code"
'        Ksldesc1.listfield2 = "description"
'        Ksldesc1.SetFocus
'        stbar.Panels(2).Text = "Select Tax Code  from the List"

   Case 14
If Record_Exists("ig_tax") = False Then Exit Sub
'        Screen.MousePointer = 11
'        SSTab1.Visible = False
'        FLG = "c"
'        Frame3.Visible = True
'        Frame3.ZOrder
'        Buttonframe.Enabled = False
'        listlb.Caption = "Taxcode Listing"
'        Ksldesc1.conn = connectstring
'        Ksldesc1.Table = "ig_tax"
'        Ksldesc1.listfield1 = "tax_code"
'        Ksldesc1.listfield2 = "description"
'        Ksldesc1.SetFocus
'        stbar.Panels(2).Text = "Select Tax Code  from the List"
 Case 12
If Record_Exists("ig_packtype") = False Then Exit Sub
'        Screen.MousePointer = 11
'        SSTab1.Visible = False
'
'        Frame3.Visible = True
'        Frame3.ZOrder
'        Buttonframe.Enabled = False
'        listlb.Caption = "Pack Type Listing"
'        Ksldesc1.conn = connectstring
'        Ksldesc1.Table = "ig_packtype"
'        Ksldesc1.listfield1 = "pack_type"
'        Ksldesc1.listfield2 = "description"
'        Ksldesc1.SetFocus
'        stbar.Panels(2).Text = "Select Tax Code  from the List"

   
End Select
End If
End Sub
Private Sub TXTFIELDS_KeyPress(Index As Integer, KeyAscii As Integer)
If Opt = "add" Or Opt = "mod" Then
Select Case Index
Case 1
   ToAlphanum txtfields(1), 5, KeyAscii
   ToUpCase txtfields(1), KeyAscii, 5
   Case 13
   ToAlphanum txtfields(13), 14, KeyAscii
   ToUpCase txtfields(1), KeyAscii, 14
Case 2
   ToAlphanum txtfields(2), 50, KeyAscii
   ToUpCase txtfields(2), KeyAscii, 50
'Case 3
'If Not (KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53) Then
'MsgBox "Enter either 1,2,3,4,5", vbInformation, head
'KeyAscii = 0
'End If
'ToNumber TXTFIELDS, 1, KeyAscii
Case 6, 9
ToFloatNo txtfields, KeyAscii
Case 10
ToFloatNo txtfields, KeyAscii
If txtfields(10).Text <> "" And KeyAscii = 9 Then
    BUTTON(9).Enabled = True
    BUTTON(9).SetFocus
 End If

Case 11
ToFloatNo txtfields, KeyAscii
End Select
End If


End Sub

Private Sub txtfields_LostFocus(Index As Integer)
If Frame3.Visible = True Then ksldesc1.SetFocus
If Opt = "add" Then
Select Case Index
Case 1
txtfields(15).Text = txtfields(0).Text + txtfields(1).Text
txtfields(15).Locked = True
Set rec = New Recordset
rec.Open "SELECT PRODUCT_code from ig_product where product_code like 'W%' and product_code='" & txtfields(15).Text & "' and divcode = '" & divcode & "'", DB, adOpenStatic, adLockOptimistic
If rec.RecordCount > 0 Then
MsgBox "Typed product is already exists", vbInformation, head
txtfields(1).Text = ""
txtfields(1).SetFocus
Exit Sub
End If
End Select
End If

If Opt = "add" Or Opt = "mod" Then

Select Case Index

Case 10
If txtfields(10).Text <> "" And IsNull(txtfields(10).Text) = False Then
 If txtfields(10).Text > 999.99 Then
      MsgBox "Invalid entry", vbInformation, head
      errflg = "h"
      txtfields(10).Text = " "
      txtfields(10).SetFocus
      Exit Sub
      Else
      If txtfields(10).Text = "" Then
      MsgBox "Enter Pack Wt", vbInformation, head
      Exit Sub
      Else
'      txtfields(11).SetFocus
      Exit Sub
      End If
      Exit Sub
      End If
      End If

 End Select
End If
End Sub

Private Sub txtFields_Validate(Index As Integer, Cancel As Boolean)
    If Opt = "add" Or Opt = "mod" Then
        Select Case Index
            Case 1
                If txtfields(1).Text = "" Then
                    MsgBox "Waste Codecannot be empty", vbInformation, head
                    Cancel = True
                End If
            Case 2
                If txtfields(2).Text = "" Then
                    MsgBox "Please enter Description", vbInformation, head
                    Cancel = True
                End If
            Case 10
                If Trim(txtfields(10).Text) = "" Or Trim(txtfields(18).Text) = "" Then Exit Sub
                If txtfields(10).Text = "" Then
                    MsgBox "Pack Wt Cannot be empty", vbInformation, head
                    Cancel = True
                ElseIf Opt = "add" Or Opt = "mod" Then
                    'BUTTON(9).SetFocus
                    Exit Sub
                End If
                
                
            Case 4
                If Trim(txtfields(4).Text) <> "" Then
                    Set Rs = New Recordset
                    Rs.Open "select product_type,description from ig_producttype where product_type = '" & Trim(txtfields(4).Text) & "'", DB, adOpenStatic
                        If Rs.RecordCount > 0 Then
                        txtfields(4).Text = Rs("product_type")
                        txtfields(5).Text = Rs("description")
                        txtfields(8).SetFocus
                        Exit Sub
                    Else
                        'SSTab1.Visible = False
                        Frame3.Visible = True
                        Frame3.ZOrder
                        Buttonframe.Enabled = False
                        listlb.Caption = "Product Type Listing"
                        ksldesc1.conn = connectstring
                        ksldesc1.Table = "ig_producttype"
                        ksldesc1.listfield1 = "product_type"
                        ksldesc1.listfield2 = "description"
                        stbar.Panels(2).Text = "Select Product Type from the List"
                        ksldesc1.SetFocus
                       Exit Sub
                        
                        
                        
                    End If
                End If
      
            Case 8
                If Trim(txtfields(8).Text) <> "" Then
                    Set Rs = New Recordset
                    Rs.Open "select tax_code,description from ig_tax where tax_code = '" & Trim(txtfields(8).Text) & "'", DB, adOpenStatic
                    If Rs.RecordCount > 0 Then
                        txtfields(8).Text = Rs("tax_code")
                        txtfields(16).Text = Rs("description")
                        txtfields(14).SetFocus
                        Exit Sub
                    Else
 '                       SSTab1.Visible = False
                        FLG = "l"
                        Frame3.Visible = True
                        Frame3.ZOrder
                        Buttonframe.Enabled = False
                        listlb.Caption = "Taxcode Listing"
                        ksldesc1.conn = connectstring
                        ksldesc1.Table = "ig_tax"
                        ksldesc1.listfield1 = "tax_code"
                        ksldesc1.listfield2 = "description"
                        ksldesc1.SetFocus
                        stbar.Panels(2).Text = "Select Tax Code  from the List"
                    End If
                End If
      
            Case 14
                If Trim(txtfields(14).Text) <> "" Then
                    Set Rs = New Recordset
                    Rs.Open "select tax_code,description from ig_tax where tax_code = '" & Trim(txtfields(14).Text) & "'", DB, adOpenStatic
                    If Rs.RecordCount > 0 Then
                        txtfields(14).Text = Rs("tax_code")
                        txtfields(17).Text = Rs("description")
                        txtfields(14).SetFocus
                        Exit Sub
                    Else
'                        SSTab1.Visible = False
                        FLG = "c"
                        Frame3.Visible = True
                        Frame3.ZOrder
                        Buttonframe.Enabled = False
                        listlb.Caption = "Taxcode Listing"
                        ksldesc1.conn = connectstring
                        ksldesc1.Table = "ig_tax"
                        ksldesc1.listfield1 = "tax_code"
                        ksldesc1.listfield2 = "description"
                        ksldesc1.SetFocus
                        stbar.Panels(2).Text = "Select Tax Code  from the List"
                    End If
                End If
                
            Case 12
                If Trim(txtfields(12).Text) <> "" Then
                    Set Rs = New Recordset
                    Rs.Open "select pack_type,description from ig_packtype where pack_type = '" & Trim(txtfields(12).Text) & "'", DB, adOpenStatic
                    If Rs.RecordCount > 0 Then
                        txtfields(12).Text = Rs("pack_type")
                        txtfields(18).Text = Rs("description")
                        Exit Sub
                    Else
                        'SSTab1.Visible = False
                        Frame3.Visible = True
                        Frame3.ZOrder
                        Buttonframe.Enabled = False
                        listlb.Caption = "Pack Type Listing"
                        ksldesc1.conn = connectstring
                        ksldesc1.Table = "ig_packtype"
                        ksldesc1.listfield1 = "pack_type"
                        ksldesc1.listfield2 = "description"
                        ksldesc1.SetFocus
                        stbar.Panels(2).Text = "Select Tax Code  from the List"
                    End If
                End If
            Case 13
                If txtfields(13).Text = "" Then
                    MsgBox "Short Code Cannot be empty", vbInformation, head
                    Cancel = True
                End If
        End Select
    End If
    Exit Sub
End Sub
    

