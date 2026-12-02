VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL[1].OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CFC4C9B4-8AE8-11D3-A1A8-008048DB5FA9}#1.1#0"; "listacx.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form sRate 
   Caption         =   "Scrap Rate"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   WindowState     =   2  'Maximized
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   10680
      Top             =   5880
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.PictureBox picStatBox 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      DrawStyle       =   2  'Dot
      DrawWidth       =   17015
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   1
      ScaleHeight     =   300
      ScaleWidth      =   4680
      TabIndex        =   14
      Top             =   2595
      Width           =   4680
   End
   Begin VB.Frame Buttonframe 
      Height          =   645
      Left            =   0
      TabIndex        =   0
      Top             =   -120
      Width           =   22050
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   13
         Left            =   5280
         Picture         =   "srate.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   25
         ToolTipText     =   "Yarn Confirmation Slip"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "srate.frx":0442
         Height          =   510
         Index           =   8
         Left            =   3720
         Picture         =   "srate.frx":088C
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Last Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Cancel          =   -1  'True
         CausesValidation=   0   'False
         DownPicture     =   "srate.frx":0BEE
         Height          =   510
         Index           =   10
         Left            =   4770
         Picture         =   "srate.frx":0EF8
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Cancel "
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "srate.frx":1274
         Height          =   510
         Index           =   9
         Left            =   4245
         Picture         =   "srate.frx":157E
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Save"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "srate.frx":1920
         Height          =   510
         Index           =   11
         Left            =   5775
         Picture         =   "srate.frx":1D6A
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Exit"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "srate.frx":20FF
         Height          =   510
         Index           =   7
         Left            =   3195
         Picture         =   "srate.frx":2549
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Previous Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   3
         Left            =   1620
         Picture         =   "srate.frx":2899
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "List"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "srate.frx":2C30
         Height          =   510
         Index           =   1
         Left            =   570
         Picture         =   "srate.frx":2F3A
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Modify"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "srate.frx":32B4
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
         Picture         =   "srate.frx":35BE
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Delete"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "srate.frx":395A
         Height          =   510
         Index           =   5
         Left            =   2145
         Picture         =   "srate.frx":3DA4
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "First Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "srate.frx":4109
         Height          =   510
         Index           =   0
         Left            =   45
         Picture         =   "srate.frx":4413
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Add"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "srate.frx":47A6
         Height          =   510
         Index           =   6
         Left            =   2670
         Picture         =   "srate.frx":4BF0
         Style           =   1  'Graphical
         TabIndex        =   1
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
         Height          =   270
         Left            =   7680
         TabIndex        =   13
         Top             =   270
         Width           =   615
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
         TabIndex        =   12
         Top             =   270
         Width           =   630
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   15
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
      Height          =   4875
      Left            =   120
      TabIndex        =   16
      Top             =   1245
      Width           =   22080
      _ExtentX        =   38947
      _ExtentY        =   8599
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   " "
      TabPicture(0)   =   "srate.frx":4F3D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "grdDataGrid"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin MSDataGridLib.DataGrid grdDataGrid 
         Height          =   4575
         Left            =   150
         TabIndex        =   17
         Top             =   120
         Width           =   21780
         _ExtentX        =   38418
         _ExtentY        =   8070
         _Version        =   393216
         AllowUpdate     =   -1  'True
         ColumnHeaders   =   -1  'True
         ForeColor       =   8388608
         HeadLines       =   2
         RowHeight       =   18
         TabAction       =   2
         WrapCellPointer =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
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
               Format          =   "0"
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
   Begin VB.Frame Frame3 
      Height          =   5100
      Left            =   150
      TabIndex        =   18
      Top             =   1020
      Visible         =   0   'False
      Width           =   9255
      Begin listacx.codelist KSLDESC1 
         Height          =   3375
         Left            =   1020
         TabIndex        =   24
         Top             =   630
         Width           =   7245
         _ExtentX        =   12779
         _ExtentY        =   5953
         caption         =   ""
      End
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "srate.frx":4F59
         Height          =   615
         Left            =   3180
         Picture         =   "srate.frx":533F
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   4170
         Width           =   1185
      End
      Begin VB.CommandButton lovcancel 
         Caption         =   "&Cancel"
         DownPicture     =   "srate.frx":5705
         Height          =   615
         Left            =   4920
         Picture         =   "srate.frx":5AE7
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   4170
         Width           =   1185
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
         TabIndex        =   22
         Top             =   120
         Width           =   8865
      End
   End
   Begin VB.Label namelbl 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404080&
      Height          =   210
      Left            =   3000
      TabIndex        =   19
      Top             =   660
      Width           =   60
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap Rate"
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
      TabIndex        =   23
      Top             =   705
      Width           =   1410
   End
End
Attribute VB_Name = "sRate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim DB As Connection
Dim Scode As String
Dim Opt As String
Dim st, ST1, st2 As String
Dim ITARY() As String
Dim cou As Integer
Dim cou1, c, pg As Integer
Dim co As Integer
Dim a As Integer
Dim cont As Integer
Dim rep As Report.ReportView
Dim FLG As String
Dim fa As String
Dim Rs As Recordset
Dim Str As String

Private Sub BUTTON_Click(Index As Integer)
On Error GoTo BUTTON_Click_Error

Select Case Index
Case 13
        Dim CrySSRate As clsCrystal
        Set CrySSRate = New clsCrystal
        
        Set CrySSRate.cryRept = Cry_ScrapRate_Setup
        
        CrySSRate.CrystalPrint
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
        'addition
        'Call VaildAdd("add")
       ' If Addallow = False Then Exit Sub
        Screen.MousePointer = 11
        Opt = "add"
        desc.Caption = "Addition"
        DB.BeginTrans
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "SELECT A.DIVCODE,A.SCRTYP,b.SCRDESC,b.uom,a.rate,A.FROM_YEARMON,A.TO_YEARMON,A.ST_PER,A.SC_PER,A.BED_PER,A.IT_PER,A.ITSC_PER,a.tax_incl,a.EDU_CESSPER,a.cess_per,a.hsc_cessper,TCS_per,ECONTCS_per,HSONTCS_per,Gst_ID FROM  IG_SCRAPRATE A,ig_scraptype B WHERE A.SCRTYP=B.SCRTYP AND A.DIVCODE=B.DIVCODE AND A.DIVCODE='" & divcode & "' and 1=2 ", DB, adOpenStatic, adLockBatchOptimistic
        Set grdDataGrid.DataSource = adoPrimaryRS
        Call gridalign
        adoPrimaryRS.AddNew
        stbar.Panels(2).Text = "Addition"
        Call adddelmod(BUTTON)


        grdDataGrid.Col = 1
        grdDataGrid.SetFocus
        grdDataGrid.Columns(15).Locked = False
        grdDataGrid.Enabled = True
        
        Str = ""
        ST1 = "y"
        stbar.Panels(2).Text = "Select the ScrapCode from the List"
        Screen.MousePointer = 0
Case 1
'modification
        'Opt = "mod"
        
        Call VaildAdd("mod")
        If Addallow = False Then Exit Sub
        
        If Record_Exists("ig_scraptype where divcode='" & divcode & "'") = False Then Exit Sub
        Opt = "mod"
        desc.Caption = "Modification"
        Screen.MousePointer = 11
      '  SSTab1.Visible = False
        stbar.Panels(2).Text = "Select Scraptype from the List"
'        Frame3.Visible = True
'        Frame3.ZOrder
'        Buttonframe.Enabled = False
'        listlb.Caption = "ScrapType Listing"
'        KSLDESC1.conn = connectstring
'        KSLDESC1.Table = "ig_scraprate a,ig_scraptype b where a.scrtyp=b.scrtyp and a.divcode=b.divcode and a.divcode='" & divcode & "'"
'        KSLDESC1.listfield1 = "(a.scrtyp + '-' + scrdesc) as Code"
'        KSLDESC1.listfield2 = "((cast(a.from_yearmon as varchar)+ '-'+ cast(a.to_yearmon as varchar))) as Yearmonth"
'        'ksldesc1.listfield1 = "a.scrtyp as Code"
'        'ksldesc1.listfield2 = "a.from_yearmon  as Yearmonth"
'        KSLDESC1.SetFocus
        
        
        LookUp.clear = True
        LookUp.query = "SELECT (a.scrtyp + '-' + scrdesc) as Code,((cast(a.from_yearmon as varchar)+ '-'+ cast(a.to_yearmon as varchar))) as Yearmonth FROM ig_scraprate a,ig_scraptype b where a.scrtyp=b.scrtyp and a.divcode=b.divcode and a.divcode='" & divcode & "'"
        LookUp.DefCol = "Description"
        LookUp.ALIGN = "4500,2500"
        LookUp.Caption = "Scrap Type Listing"
        LookUp.Show vbModal
        If LookUp.Cancel = False Then
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "SELECT A.DIVCODE,A.SCRTYP,b.SCRDESC,b.uom,a.rate,A.FROM_YEARMON,A.TO_YEARMON,A.ST_PER,A.SC_PER,A.BED_PER,A.IT_PER,A.ITSC_PER,a.tax_incl,EDU_CESSPER,Cess_Per,HSC_CESSPER,TCS_per,ECONTCS_per,HSONTCS_per,Gst_ID FROM  IG_SCRAPRATE A,ig_scraptype B WHERE A.SCRTYP=B.SCRTYP AND A.DIVCODE=B.DIVCODE AND A.DIVCODE='" & divcode & "' and a.scrtyp='" & Mid$(LookUp.Fields(0), 1, InStr(LookUp.Fields(0), "-") - 1) & "' and a.from_yearmon='" & Mid$(LookUp.Fields(1), 1, InStr(LookUp.Fields(1), "-") - 1) & "' and a.to_yearmon='" & Right(LookUp.Fields(1), InStr(LookUp.Fields(1), "-") - 1) & "'", DB, adOpenStatic, adLockBatchOptimistic
            Set grdDataGrid.DataSource = adoPrimaryRS
            Call gridalign
            If Opt = "mod" Then
                grdDataGrid.Columns(2).Locked = True
                grdDataGrid.Columns(3).Locked = False
                grdDataGrid.Columns(4).Locked = False
                grdDataGrid.Columns(5).Locked = False
                grdDataGrid.Columns(6).Locked = False
            End If
            Else
            Exit Sub
        End If
        Opt = "mod"
        gridalign
        DB.BeginTrans
        Call adddelmod(BUTTON)
        Screen.MousePointer = 0

'        db.BeginTrans
'        Set adoPrimaryRS = New Recordset
'        adoPrimaryRS.Open "SELECT A.DIVCODE,A.SCRTYP,b.SCRDESC,b.uom,rate,A.FROM_YEARMON,A.TO_YEARMON,A.ST_PER,A.SC_PER,A.BED_PER,A.IT_PER,A.ITSC_PER,A.TAX_INCL,EDU_CESSPER,cess_per FROM  IG_SCRAPRATE A,ig_scraptype B WHERE A.SCRTYP=B.SCRTYP AND A.DIVCODE=B.DIVCODE AND A.DIVCODE='" & divcode & "'", db, adOpenStatic, adLockBatchOptimistic
'        Set GRDDATAGRID.DataSource = adoPrimaryRS
'        Call gridalign
'        Call adddelmod(BUTTON)
'        Call ENABLCONTLS
'        GRDDATAGRID.Columns(2).Locked = True
'        GRDDATAGRID.Columns(3).Locked = False
'        SSTab1.Enabled = True
'        stbar.Panels(2).Text = "Modify the Description and click Save."
'        Screen.MousePointer = 0
'
Case 2
'Deletion
    'Opt = "del"
      Call VaildAdd("del")
      If Addallow = False Then Exit Sub
      
    If Record_Exists("ig_scraprate") = False Then Exit Sub
        Opt = "del"
        desc.Caption = "Deletion"
        Screen.MousePointer = 11
        'SSTab1.Visible = False
        stbar.Panels(2).Text = "Select Scraptype from the List"
'        Frame3.Visible = True
'        Frame3.ZOrder
'        Buttonframe.Enabled = False
'        listlb.Caption = "ScrapType Listing"
'        ksldesc1.conn = connectstring
'        ksldesc1.Table = "ig_scraprate a,ig_scraptype b where a.scrtyp=b.scrtyp and a.divcode=b.divcode and a.divcode='" & divcode & "'"
'        ksldesc1.listfield1 = "(a.scrtyp + '-' + scrdesc) as Code"
'        ksldesc1.listfield2 = "((cast(a.from_yearmon as varchar)+ '-'+ cast(a.to_yearmon as varchar))) as Yearmonth"
'        'ksldesc1.listfield1 = "a.scrtyp as Code"
'        'ksldesc1.listfield2 = "a.from_yearmon  as Yearmonth"
'        ksldesc1.SetFocus
        LookUp.clear = True
        LookUp.query = "SELECT (a.scrtyp + '-' + scrdesc) as Code,((cast(a.from_yearmon as varchar)+ '-'+ cast(a.to_yearmon as varchar))) as Yearmonth FROM ig_scraprate a,ig_scraptype b where a.scrtyp=b.scrtyp and a.divcode=b.divcode and a.divcode='" & divcode & "'"
        LookUp.DefCol = "Description"
        LookUp.ALIGN = "4500,2500"
        LookUp.Caption = "Scrap Type Listing"
        LookUp.Show vbModal
        If LookUp.Cancel = False Then
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "SELECT A.DIVCODE,A.SCRTYP,b.SCRDESC,b.uom,a.rate,A.FROM_YEARMON,A.TO_YEARMON,A.ST_PER,A.SC_PER,A.BED_PER,A.IT_PER,A.ITSC_PER,a.tax_incl,EDU_CESSPER,Cess_Per,HSC_CESSPER,TCS_per,ECONTCS_per,HSONTCS_per,Gst_ID FROM  IG_SCRAPRATE A,ig_scraptype B WHERE A.SCRTYP=B.SCRTYP AND A.DIVCODE=B.DIVCODE AND A.DIVCODE='" & divcode & "' and a.scrtyp='" & Mid$(LookUp.Fields(0), 1, InStr(LookUp.Fields(0), "-") - 1) & "' and a.from_yearmon='" & Mid$(LookUp.Fields(1), 1, InStr(LookUp.Fields(1), "-") - 1) & "' and a.to_yearmon='" & Right(LookUp.Fields(1), InStr(LookUp.Fields(1), "-") - 1) & "'", DB, adOpenStatic, adLockBatchOptimistic
            Set grdDataGrid.DataSource = adoPrimaryRS
            Call gridalign
            If Opt = "mod" Then
                grdDataGrid.Columns(2).Locked = True
                grdDataGrid.Columns(3).Locked = False
                grdDataGrid.Columns(4).Locked = False
                grdDataGrid.Columns(5).Locked = False
                grdDataGrid.Columns(6).Locked = False
            End If
        Else
        Exit Sub
        End If
        DB.BeginTrans
        Call adddelmod(BUTTON)
        Screen.MousePointer = 0



    
    Case 3
    'Report
        If Record_Exists("ig_scraptype WHERE DIVCODE='" & divcode & "'") = False Then Exit Sub
            Screen.MousePointer = 11
            Set rep = New Report.ReportView
            a = FreeFile
            Dim pg As Integer
            Dim co As Integer
            Dim pl As Integer
            pg = 1
            co = 0
            'Open "c:\scrap.txt" For Output As #a
             Open KALFOLDERDATA & "\scrap.TXT" For Output As #a
            Call header(pg, co)
            c = 7
            For I = 1 To Rs.RecordCount
                Print #a, Space(5) + Padr(Rs("scrtyp"), 6, " ") & Space(2); Padr(Rs("scrdesc"), 38, " "); Space(1) & Padr(Rs("UOM"), 6, " "); Padl(INF(Rs("rate"), 2), 9, " "); Padl(INF(Rs("st_per"), 2), 7, " "); Padl(INF(Rs("sc_per"), 2), 7, " "); Padl(INF(Rs("bed_per"), 2), 8, " "); Padl(INF(Rs("it_per"), 2), 6, " "); Padl(INF(Rs("itsc_per"), 2), 8, " "); Padl(INF(Rs("EDU_CESSPER"), 2), 8, " ") + Padl(INF(Rs("CESS_PER"), 2), 8, " ")
                c = c + 1
                    If c > pagelen Then
                        Print #a, Space(5) + String(118, "-")
                        Print #a, Chr(12)
                        pg = pg + 1
                        c = 0
                        Call header(pg, co)
                        c = 7
                    End If
                Rs.MoveNext
            Next
            Print #a, Space(5) + String(118, "-")
            Print #a, Chr(12)
            Close #a
'            Open "c:\scrap.bat" For Output As #a
'            Print #a, "cd\"
'            Print #a, "c:"
'            Print #a, "cd\"
'            Print #a, "type scrap.txt > prn"
'            Close #a
'            REP.txtfile = "c:\scrap.txt"
'            REP.Batfile = "c:\scrap.bat"

            a = FreeFile
            Call KALBATPROCESS("scrap")
            Screen.MousePointer = 0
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
            MsgBox " No Records Found", vbi, head
        End If
Case 9
'Save
        If Opt = "add" Then
        adoPrimaryRS.MoveFirst
        Do While Not adoPrimaryRS.EOF
            If Trim(grdDataGrid.Columns(1).Text) = "" Then
                adoPrimaryRS.Delete
            Else
            If adoPrimaryRS.RecordCount = 1 And grdDataGrid.Columns(3).Text = "" And grdDataGrid.Columns(3).Text = "" Then
                MsgBox "Can't Save Empty Records", vbInformation, head
                grdDataGrid.Col = 3
                grdDataGrid.SetFocus
                Exit Sub
            ElseIf grdDataGrid.Columns(19).Text = "" Then
                MsgBox "GST_ID Should Not Empty", vbInformation, head
                grdDataGrid.Col = 7
                grdDataGrid.SetFocus
                Exit Sub
            ElseIf Len(grdDataGrid.Columns(5).Text) <> 6 Then
                MsgBox "Enter the From Year month", vbInformation, head
                grdDataGrid.Col = 5
                grdDataGrid.SetFocus
                Exit Sub
            ElseIf Len(grdDataGrid.Columns(6).Text) <> 6 Then
                MsgBox "Enter the To Year month", vbInformation, head
                grdDataGrid.Col = 6
                grdDataGrid.SetFocus
                Exit Sub
            ElseIf Len(grdDataGrid.Columns(4).Text) = 0 Then
                MsgBox "Enter the Rate", vbInformation, head
                grdDataGrid.Col = 4
                grdDataGrid.SetFocus
                Exit Sub
            End If
        End If
        adoPrimaryRS("uom") = grdDataGrid.Columns(3).Text
        adoPrimaryRS.MoveNext
    Loop
        End If

        
        Screen.MousePointer = 11

        If Opt = "add" Then
            adoPrimaryRS.MoveFirst
            Do While Not adoPrimaryRS.EOF
                If Trim(grdDataGrid.Columns(2).Text) = "" Then
                    adoPrimaryRS.Delete
                Else
                    DB.Execute "insert into IG_SCRAPRATE(divcode,scrtyp,rate,from_yearmon,to_yearmon,st_per,sc_per,bed_per,it_per,itsc_per,TAX_INCL,EDU_CESSPER,cess_per,HSC_CESSPER,TCS_per,ECONTCS_per,HSONTCS_per,Gst_ID) values('" & divcode & "','" & grdDataGrid.Columns(1).Text & "','" & Val(grdDataGrid.Columns(4).Text) & "','" & grdDataGrid.Columns(5).Text & "','" & grdDataGrid.Columns(6).Text & "','" & Val(grdDataGrid.Columns(7).Text) & "','" & Val(grdDataGrid.Columns(8).Text) & "','" & Val(grdDataGrid.Columns(9).Text) & "','" & Val(grdDataGrid.Columns(10).Text) & "','" & Val(grdDataGrid.Columns(11).Text) & "','" & grdDataGrid.Columns(12).Text & "','" & Val(grdDataGrid.Columns(13).Text) & "','" & Val(grdDataGrid.Columns(14).Text) & "','" & Val(grdDataGrid.Columns(15).Text) & "'," & Val(grdDataGrid.Columns(16).Text) & "," & Val(grdDataGrid.Columns(17).Text) & "," & Val(grdDataGrid.Columns(18).Text) & ",'" & grdDataGrid.Columns(19).Text & "')"
                End If
                adoPrimaryRS.MoveNext
            Loop
            Opt = "add"
        stbar.Panels(2).Text = "Record Saved Successfully"
        DB.CommitTrans
        Screen.MousePointer = 0
        MsgBox "Record Saved Successfully", vbInformation, head
        Call QUERY_MODE
        Exit Sub
        End If

        If Opt = "mod" Then
           If grdDataGrid.Columns(19).Text = "" Then
              MsgBox "GST_ID Should Not Empty", vbInformation, head
              grdDataGrid.Col = 7
              grdDataGrid.SetFocus
              Exit Sub
           End If
            'adoPrimaryRS.MoveFirst
            'Do While Not adoPrimaryRS.EOF
               'DB.Execute "UPDATE  IG_SCRAPRATE SET from_yearmon='" & GRDDATAGRID.Columns(5).Text & "',TO_yearmon='" & GRDDATAGRID.Columns(6).Text & "',RATE='" & GRDDATAGRID.Columns(4).Text & "',cess_per='" & GRDDATAGRID.Columns(14).Text & "',edu_cessper='" & GRDDATAGRID.Columns(13).Text & "',tax_incl='" & GRDDATAGRID.Columns(12).Text & "',itsc_per='" & GRDDATAGRID.Columns(11).Text & "',it_per='" & GRDDATAGRID.Columns(10).Text & "',bed_per='" & GRDDATAGRID.Columns(9).Text & "',sc_per='" & GRDDATAGRID.Columns(8).Text & "',st_per='" & GRDDATAGRID.Columns(7).Text & "',HSC_CESSper='" & GRDDATAGRID.Columns(15).Text & "' WHERE DIVCODE='" & divcode & "' AND SCRTYP= '" & GRDDATAGRID.Columns(1).Text & "' and from_yearmon='" & GRDDATAGRID.Columns(5).Text & "' and to_yearmon = '" & GRDDATAGRID.Columns(6).Text & "'", a
               
               DB.Execute "UPDATE  IG_SCRAPRATE SET from_yearmon=" & Val(grdDataGrid.Columns(5).Text) & ",TO_yearmon=" & Val(grdDataGrid.Columns(6).Text) & ",RATE=" & Val(grdDataGrid.Columns(4).Text) & ",cess_per=" & Val(grdDataGrid.Columns(14).Text) & ",edu_cessper=" & Val(grdDataGrid.Columns(13).Text) & ",tax_incl='" & grdDataGrid.Columns(12).Text & "',itsc_per=" & Val(grdDataGrid.Columns(11).Text) & ",it_per=" & Val(grdDataGrid.Columns(10).Text) & ",bed_per=" & Val(grdDataGrid.Columns(9).Text) & ",sc_per=" & Val(grdDataGrid.Columns(8).Text) & ",st_per=" & Val(grdDataGrid.Columns(7).Text) & ",HSC_CESSper=" & Val(grdDataGrid.Columns(15).Text) & " , TCS_per=" & Val(grdDataGrid.Columns(16).Text) & ",ECONTCS_per=" & Val(grdDataGrid.Columns(17).Text) & _
                          ",HSONTCS_per=" & Val(grdDataGrid.Columns(18).Text) & ",GST_ID='" & grdDataGrid.Columns(19).Text & "' WHERE DIVCODE='" & divcode & "' AND SCRTYP= '" & grdDataGrid.Columns(1).Text & "' and from_yearmon=" & Val(grdDataGrid.Columns(5).Text) & " and to_yearmon = " & Val(grdDataGrid.Columns(6).Text) & " ", a
            'adoPrimaryRS.MoveNext
            'Loop
            adoPrimaryRS.Update
            'adoPrimaryRS.UpdateBatch adAffectAllChapters
            DB.CommitTrans
            stbar.Panels(2).Text = "Record Modified Successfully"
            Screen.MousePointer = 0
            MsgBox "Record Modified Successfully", vbInformation, head
            Opt = " "
            Call QUERY_MODE
            BUTTON(0).SetFocus
            Exit Sub

        End If

        If Opt = "del" Then
            On Error GoTo deler
             a% = MsgBox("Do you want to delete?", vbYesNo, head)
             If a = 6 Then
                 DB.Execute ("delete from ig_scraprate where scrtyp='" & grdDataGrid.Columns(1).Text & "' and divcode = '" & divcode & "' and from_yearmon='" & grdDataGrid.Columns(5).Text & "' and to_yearmon='" & grdDataGrid.Columns(6).Text & "' and divcode='" & divcode & "'")
                 DB.CommitTrans
                 Screen.MousePointer = 0
                 MsgBox "Record Deleted Successfully", vbInformation, head
                 stbar.Panels(2).Text = "Record Deleted Successfully"
                 Opt = " "
                Screen.MousePointer = 0
                Call QUERY_MODE
                BUTTON(0).SetFocus
         Else
                Opt = " "
                stbar.Panels(2).Text = "Operation Cancelled"
                MsgBox "Deletion cancelled", vbInformation, head
                Screen.MousePointer = 0
                Call QUERY_MODE
                BUTTON(0).SetFocus
                DB.RollbackTrans
        End If
End If

delerr:
      If err = -2147217900 Then
        MsgBox "This Scrap code cannot be deleted as dependencies exist", vbInformation, head
        Opt = " "
        Call QUERY_MODE
        Screen.MousePointer = 0
        Exit Sub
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
        Call QUERY_MODE
        Call cancl(BUTTON, GSNO)
        Call NEWFORM(BUTTON, GSNO)
        Exit Sub

Case 11
    'EXIT
    Reset
Unload Me
Set State = Nothing
End Select
Exit Sub
deler:
       If err = -2147217900 Then
        MsgBox "This unit code cannot be deleted as dependencies exist ", vbInformation, head
        Screen.MousePointer = 0
        DB.RollbackTrans
        Opt = " "
        Call QUERY_MODE
        Exit Sub
       ElseIf err = -2147217842 Then
        'MsgBox "Empty Record Cannot be Saved", vbInformation, head
       If grdDataGrid.Col = 0 And IsNull(grdDataGrid.Columns(0).Text) Then
            MsgBox "Empty Record Cannot be Saved", vbInformation, head
            DB.RollbackTrans
            Call QUERY_MODE
       Else
             MsgBox "Description should not Empty", vbInformation, head
             grdDataGrid.Col = 1
             Opt = tmp
       End If
        Screen.MousePointer = 0
        grdDataGrid.SetFocus
       Else
        Opt = "add"
        Screen.MousePointer = 0
        MsgBox "This Unit Code already exists", vbInformation, head
    st = "B"
    grdDataGrid.Col = 0
    End If


Exit Sub
BUTTON_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure BUTTON_Click of Form sRate", vbInformation, head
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
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_KeyDown of Form sRate", vbInformation, head
End Sub

Private Sub grdDataGrid_AfterColEdit(ByVal ColIndex As Integer)
Select Case ColIndex
    Case 8, 9, 10, 11, 13, 14, 15, 16, 17, 18
        Call ToNumPer(grdDataGrid, 5, ColIndex)
End Select
On Error Resume Next
Dim Rs As Recordset
If ColIndex = 12 Then
If grdDataGrid.Columns(12).Text = "Y" Or grdDataGrid.Columns(12).Text = "y" Or grdDataGrid.Columns(12).Text = "n" Or grdDataGrid.Columns(12).Text = "N" Or grdDataGrid.Columns(12).Text = " " Then

Else
    MsgBox " Enter Y or N ", vbInformation, head
    grdDataGrid.Columns(12).value = ""
    Exit Sub
End If
End If
If ColIndex = 5 Then
    If Len(grdDataGrid.Columns(5).Text) >= 6 Then
    If Right(grdDataGrid.Columns(5).Text, 2) > 12 Then
        MsgBox "Enter Valid Data", vbInformation, head
        grdDataGrid.Columns(5) = Format(pdate, "yyyymm")
        Exit Sub
    End If
    Else
        MsgBox "Enter Valid Data", vbInformation, head
        adoPrimaryRS(5).value = Format(pdate, "yyyymm")
        Exit Sub
    End If
End If
If ColIndex = 6 Then
    If Len(grdDataGrid.Columns(6).Text) >= 6 Then
    If Right(grdDataGrid.Columns(6).Text, 2) > 12 Then
        MsgBox "Enter Valid Data", vbInformation, head
        grdDataGrid.Columns(6) = Format(yldate, "yyyymm")
        Exit Sub
    End If
    Else
        MsgBox "Enter Valid Data", vbInformation, head
        adoPrimaryRS(6).value = Format(yldate, "yyyymm")
        Exit Sub
    End If

    If grdDataGrid.Columns(2).Text = Empty Or grdDataGrid.Columns(2).Text = "" Then
        stbar.Panels(2).Text = "Description should not repeat"
    Else
        Set Rs = New Recordset
        Rs.Open "select 'X'  from IG_SCRAPRATE where SCRTYP= '" & Trim(grdDataGrid.Columns(1).Text) & "' and divcode='" & divcode & "' AND FROM_YEARMON='" & grdDataGrid.Columns(5).Text & "' AND TO_YEARMON= '" & grdDataGrid.Columns(6).Text & "'", DB, adOpenStatic, adLockBatchOptimistic
        If Not Rs.BOF Then
            stbar.Panels(2).Text = "Description should not repeat"
            SendKeys ("{delete}")
            grdDataGrid.Col = 4
            grdDataGrid.SetFocus
            st = "A"
            Exit Sub
        End If
        'Opt = "  "
        Code = Trim(grdDataGrid.Columns(1).Text & grdDataGrid.Columns(5).Text & grdDataGrid.Columns(6).Text)
        a = adoPrimaryRS.AbsolutePosition
        adoPrimaryRS.MoveFirst
        For I = 1 To adoPrimaryRS.RecordCount
            If (a) <> I Then
            If Code = Trim(adoPrimaryRS(1).value & adoPrimaryRS(5).value & adoPrimaryRS(6).value) Then
                stbar.Panels(2).Text = "This record Already Defined"
                MsgBox "This record Already Defined", vbInformation, head
                adoPrimaryRS.AbsolutePosition = a
                SendKeys ("{delete}")
                grdDataGrid.Col = 5
                grdDataGrid.SetFocus
                st = "A"
         '       Opt = "add"
                Exit Sub
            End If
            End If
            If I <> adoPrimaryRS.RecordCount Then
                adoPrimaryRS.MoveNext
            End If
        Next I
        'Opt = "add"
    End If
End If
End Sub

Private Sub grddatagrid_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo grddatagrid_KeyDown_Error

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
grddatagrid_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure GRDDATAGRID_KeyDown of Form sRate", vbInformation, head
End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)



On Error GoTo GrdDatagrid_KeyPress_Error

If grdDataGrid.Col = 7 Then
   If KeyAscii <> vbKeyReturn And KeyAscii <> vbKeyTab Then
      KeyAscii = 0
   End If
End If

If (Opt = "add" Or Opt = "mod") Then
            If grdDataGrid.Col = 1 Then Call ToAlphaNumber(grdDataGrid, 10, KeyAscii)
            If grdDataGrid.Col = 2 Then Call ToAlphaNumber(grdDataGrid, 50, KeyAscii)
            If grdDataGrid.Col = 3 Then Call ToAlphaNumber(grdDataGrid, 5, KeyAscii)
            If grdDataGrid.Col = 4 Then Call ToNum(grdDataGrid, 9, KeyAscii)
            If grdDataGrid.Col = 5 Then Call ToNumber(grdDataGrid, 6, KeyAscii)
            If grdDataGrid.Col = 6 Then Call ToNumber(grdDataGrid, 6, KeyAscii)
            If grdDataGrid.Col = 7 Then Call ToNum(grdDataGrid, 3, KeyAscii)
            If grdDataGrid.Col = 8 Then Call ToNum(grdDataGrid, 3, KeyAscii)
            If grdDataGrid.Col = 9 Then Call ToNum(grdDataGrid, 3, KeyAscii)
            If grdDataGrid.Col = 10 Then Call ToNum(grdDataGrid, 3, KeyAscii)
            If grdDataGrid.Col = 11 Then Call ToNum(grdDataGrid, 3, KeyAscii)
            If grdDataGrid.Col = 13 Then Call ToNum(grdDataGrid, 3, KeyAscii)
            If grdDataGrid.Col = 14 Then Call ToNum(grdDataGrid, 3, KeyAscii)
            If grdDataGrid.Col = 15 Then Call ToNum(grdDataGrid, 3, KeyAscii)
            If grdDataGrid.Col = 16 Then Call ToNum(grdDataGrid, 3, KeyAscii)
            If grdDataGrid.Col = 17 Then Call ToNum(grdDataGrid, 3, KeyAscii)
            If grdDataGrid.Col = 18 Then Call ToNum(grdDataGrid, 3, KeyAscii)
    
  
    If grdDataGrid.Col = 18 And (adoPrimaryRS.RecordCount = adoPrimaryRS.AbsolutePosition) And KeyAscii = 9 Then
        adoPrimaryRS.AddNew
        grdDataGrid.Col = 1
        grdDataGrid.SetFocus
    End If
'    If GRDDATAGRID.COL = 16 Then
'     Call ToUpCase(GRDDATAGRID, KeyAscii, 1)
'     If KeyAscii <> 89 And KeyAscii <> 78 And KeyAscii <> 8 And KeyAscii <> 9 Then
'       KeyAscii = 0
'     End If
'    End If
End If
If Opt = "add" Or Opt = "mod" Then
  Select Case grdDataGrid.Col
    Case 1
        stbar.Panels(2).Text = " Select Code form the List"
    Case 4
        stbar.Panels(2).Text = " Enter Rate a maximum of 5 Numbers with a maximum of 2 decimals"
    Case 5
        stbar.Panels(2).Text = " Enter From Yearmon"
    Case 6
        stbar.Panels(2).Text = " Enter To Yearmon"
    Case 7
        stbar.Panels(2).Text = " Enter Tax % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 8
        stbar.Panels(2).Text = " Enter Surcharge % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 9
        stbar.Panels(2).Text = " Enter B.E.D % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 10
        stbar.Panels(2).Text = " Enter IT % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 11
        stbar.Panels(2).Text = " Enter IT Surcharge % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 12
        stbar.Panels(2).Text = " Enter Tax Incl Y or N"
    Case 13
        stbar.Panels(2).Text = " Enter Edu. Cess % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 14
        stbar.Panels(2).Text = " Enter Cess % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 15
        stbar.Panels(2).Text = " Enter H.Sc Cess % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 16
        stbar.Panels(2).Text = " Enter TCS % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 17
        stbar.Panels(2).Text = " Enter Edu. Cess on TCS % a maximum of 3 Numbers with a maximum of 2 decimals"
    Case 18
        stbar.Panels(2).Text = " Enter H.Sc Cess on TCS % a maximum of 3 Numbers with a maximum of 2 decimals"
    End Select
 End If


Exit Sub
GrdDatagrid_KeyPress_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure GRDDATAGRID_KeyPress of Form sRate", vbInformation, head
End Sub

Private Sub grdDataGrid_MouseDown(BUTTON As Integer, Shift As Integer, X As Single, Y As Single)
On Error Resume Next
If Opt = "add" Then
    namelbl = grdDataGrid.Columns(2).Text & " - " & grdDataGrid.Columns(3).Text
End If
End Sub

'Private Sub grdDataGrid_MouseMove(BUTTON As Integer, Shift As Integer, x As Single, Y As Single)
'On Error Resume Next
'If Opt = "add" Then
'    namelbl = GRDDATAGRID.Columns(2).Text & " - " & GRDDATAGRID.Columns(3).Text
'End If
'End Sub

Private Sub grdDataGrid_MouseUp(BUTTON As Integer, Shift As Integer, X As Single, Y As Single)
On Error Resume Next
If Opt = "add" Then
    namelbl = grdDataGrid.Columns(2).Text & " - " & grdDataGrid.Columns(3).Text
End If
End Sub

Private Sub grdDataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo grdDataGrid_RowColChange_Error


If Opt = "add" Then
    If grdDataGrid.Col = 2 Then
        Set Rs = New Recordset
        Rs.Open "Select scrdesc,uom from ig_scraptype where scrtyp='" & grdDataGrid.Columns(1).Text & "'", DB, adOpenStatic
        If Not Rs.EOF Then
            grdDataGrid.Columns(2).Text = Rs(0)
            grdDataGrid.Columns(3).Text = Rs(1)
            namelbl.Caption = Rs(0) & " -  " & Rs(1)
            grdDataGrid.Col = 4
            grdDataGrid.SetFocus
            Exit Sub
        Else
        LookUp.clear = True
        LookUp.query = "select scrtyp as Code,scrdesc as Description from ig_scraptype where divcode='" & divcode & "'"
        LookUp.DefCol = "Description"
        LookUp.ALIGN = "1500,4500"
        LookUp.Caption = "Scrap Type Listing"
        LookUp.Show vbModal
        If LookUp.Cancel = False Then
            Call gridalign
             grdDataGrid.Columns(1).Text = LookUp.Fields(0)
             grdDataGrid.Columns(2).Text = LookUp.Fields(1)
             Set Rs = New Recordset
             Rs.Open "Select uom from ig_scraptype where scrtyp='" & LookUp.Fields(0) & "'", DB, adOpenStatic
             If Not Rs.EOF Then grdDataGrid.Columns(3).Text = Rs(0)
             grdDataGrid.Columns(1).Locked = False
             grdDataGrid.Columns(2).Locked = True
             grdDataGrid.Columns(3).Locked = True
             namelbl.Caption = LookUp.Fields(0) & " - " & Rs(0)
             grdDataGrid.Col = 4
             grdDataGrid.SetFocus
             Exit Sub
            Else
            grdDataGrid.Columns(1).Text = " "
            grdDataGrid.Columns(2).Text = " "
            grdDataGrid.Col = 1
            grdDataGrid.SetFocus
            Exit Sub
         End If
           
        End If
   
     End If
End If
If Opt = "add" Or Opt = "mod" Then
    If grdDataGrid.Col = 8 Then
    Dim Taxcode As String
    Taxcode = Trim(grdDataGrid.Columns(19).Text)
    
    ' Validate tax code entry
    If Taxcode <> "" And Taxcode <> " " Then
        Set Rs = New Recordset
        
        ' Use proper SQL escaping
        Rs.Open "Select st_per,TAX_CODE from IG_TAX where TAX_CODE='" & Replace(Taxcode, "'", "''") & "' AND taxstatus='Y'", DB, adOpenStatic
        
        If Not Rs.EOF Then
            grdDataGrid.Columns(7).value = Rs!st_per
            grdDataGrid.Columns(19).value = Rs!tax_code
            Rs.Close
            Set Rs = Nothing
            grdDataGrid.Col = 8
            grdDataGrid.SetFocus
            Exit Sub
        End If
        
        Rs.Close
        Set Rs = Nothing
    End If
    
    ' Show lookup if tax code not found or empty
    LookUp.clear = True
    LookUp.query = "select TAX_CODE as GST_ID,DESCRIPTION as DESCRIPTION,ST_PER as GST_PER from ig_tax where taxstatus='Y' ORDER BY DESCRIPTION"
    LookUp.DefCol = "Description"
    LookUp.ALIGN = "1500,4500,1500"
    LookUp.Caption = "Tax Type Listing"
    LookUp.Show vbModal
    
    If LookUp.Cancel = False Then
        Call gridalign
        grdDataGrid.Columns(7).Text = LookUp.Fields(2)
        grdDataGrid.Columns(19).Text = LookUp.Fields(0)
        grdDataGrid.Col = 8  ' Move to next column after selection
    Else
        'grdDataGrid.Columns(7).Text = " "
        'grdDataGrid.Columns(7).Text = ""
        'grdDataGrid.Columns(19).Text = " "
        grdDataGrid.Col = 7
    End If
    
    grdDataGrid.SetFocus
End If
     
         If grdDataGrid.Col = 6 Then
            If CStr(Year(pdate)) <> CStr(Left(grdDataGrid.Columns(5).Text, 4)) Then
                grdDataGrid.Col = 5
                grdDataGrid.SetFocus
                Exit Sub
            End If
            If Val(Right(grdDataGrid.Columns(5).Text, 2)) >= 1 And Val(Right(grdDataGrid.Columns(5).Text, 2)) <= 12 Then
            Else
                grdDataGrid.Col = 5
                grdDataGrid.SetFocus
                Exit Sub
            End If
    End If
    
    
End If


Exit Sub
grdDataGrid_RowColChange_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure grdDataGrid_RowColChange of Form sRate", vbInformation, head
End Sub

Private Sub lovcancel_Click()
On Error GoTo lovcancel_Click_Error

    Frame3.Visible = False
    SSTab1.Visible = True
    Buttonframe.Enabled = True
    'Opt = " "
    'Call query_mode
    'BUTTON(0).SetFocus


Exit Sub
lovcancel_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovcancel_Click of Form sRate", vbInformation, head
End Sub

Private Sub lovok_Click()
On Error GoTo lovok_Click_Error

Frame3.Visible = False
    Buttonframe.Enabled = True
    SSTab1.Visible = True
    If Opt = "add" Or Opt = "mod" Or Opt = "del" Then
        Select Case Ksldesc1.listfield2
        Case "((cast(a.from_yearmon as varchar)+ '-'+ cast(a.to_yearmon as varchar))) as Yearmonth"
        '"scrtyp as code ", "(a.from_yearmon||'-'||a.to_yearmon) as Yearmonth"
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "SELECT A.DIVCODE,A.SCRTYP,b.SCRDESC,b.uom,a.rate,A.FROM_YEARMON,A.TO_YEARMON,A.ST_PER,A.SC_PER,A.BED_PER,A.IT_PER,A.ITSC_PER,a.tax_incl,EDU_CESSPER,Cess_Per,HSC_CESSPER,Gst_ID FROM  IG_SCRAPRATE A,ig_scraptype B WHERE A.SCRTYP=B.SCRTYP AND A.DIVCODE=B.DIVCODE AND A.DIVCODE='" & divcode & "' and a.scrtyp='" & Mid$(Ksldesc1.Code, 1, InStr(Ksldesc1.Code, "-") - 1) & "' and a.from_yearmon='" & Mid$(Ksldesc1.Description, 1, InStr(Ksldesc1.Description, "-") - 1) & "' and a.to_yearmon='" & Right(Ksldesc1.Description, InStr(Ksldesc1.Description, "-") - 1) & "'", DB, adOpenStatic, adLockBatchOptimistic
            Set grdDataGrid.DataSource = adoPrimaryRS
            Call gridalign
            If Opt = "mod" Then
                grdDataGrid.Columns(2).Locked = True
                grdDataGrid.Columns(3).Locked = False
                grdDataGrid.Columns(4).Locked = False
                grdDataGrid.Columns(5).Locked = False
                grdDataGrid.Columns(6).Locked = False
            End If
            If Opt = "del" Then
                BUTTON(9).SetFocus
                For I = 0 To adoPrimaryRS.Fields.count - 1
                    grdDataGrid.Columns(I).Locked = True
                Next
            End If
            Exit Sub
            
        Case "scrtyp as code"
             grdDataGrid.Columns(1).Text = Ksldesc1.Description
             grdDataGrid.Columns(2).Text = Ksldesc1.Code
             Set Rs = New Recordset
             Rs.Open "Select uom from ig_scraptype where scrtyp='" & Ksldesc1.Description & "'", DB, adOpenStatic
             If Not Rs.EOF Then grdDataGrid.Columns(3).Text = Rs(0)
             grdDataGrid.Columns(1).Locked = False
             grdDataGrid.Columns(2).Locked = True
             grdDataGrid.Columns(3).Locked = True
             namelbl.Caption = Ksldesc1.Code & " - " & Rs(0)
             grdDataGrid.Col = 4
             grdDataGrid.SetFocus
             Exit Sub
             
        End Select
        
    End If


Exit Sub
lovok_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovok_Click of Form sRate", vbInformation, head
End Sub

Private Sub Form_Load()
On Error GoTo Form_Load_Error

    Set DB = New Connection
    DB.CursorLocation = adUseClient
    DB.Open connectstring
    desc.Caption = "query"
    DATLAB.Caption = Date
    Opt = "qry"
    stbar.Panels(1).Text = head
    SSTab1.Visible = True
    SSTab1.ZOrder
    Call QUERY_MODE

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
    'BUTTON(12).ToolTipText = "Print (Ctrl P)"
   ' BUTTON(13).ToolTipText = "Crystal (Ctrl Y)"


Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form sRate", vbInformation, head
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
    stbar.Panels(2).Text = "Record " & CStr(adoPrimaryRS.AbsolutePosition) & " of " & CStr(adoPrimaryRS.RecordCount)
    'stbar.Panels(2).Text = "Total Record :" & CStr(adoPrimaryRS.RecordCount)
    End If
    On Error GoTo eee
  
'  If adoPrimaryRS.RecordCount = 0 Then
'        stbar.Panels(2).Text = "No Records Found"
'   End If
    Exit Sub
eee:
End Sub
Public Sub QUERY_MODE()
On Error GoTo query_mode_Error

    If Opt = " " Or Opt = "qry" Or Opt = "add" Then
        SSTab1.Visible = True
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "SELECT A.DIVCODE,A.SCRTYP,b.SCRDESC,b.uom,A.rATE,A.FROM_YEARMON,A.TO_YEARMON,A.ST_PER,A.SC_PER,A.BED_PER,A.IT_PER,A.ITSC_PER,A.TAX_INCL,EDU_CESSPER,CESS_PER,A.HSC_CESSPER,TCS_per,ECONTCS_per,HSONTCS_per,Gst_ID FROM  IG_SCRAPRATE A,ig_scraptype B WHERE A.SCRTYP=B.SCRTYP AND A.DIVCODE=B.DIVCODE AND A.DIVCODE='" & divcode & "' and a.to_yearmon > '" & Format(yfdate, "yyyymm") & "'", DB, adOpenStatic
        If adoPrimaryRS.RecordCount > 0 Then
            Set grdDataGrid.DataSource = adoPrimaryRS
            desc.Caption = "Query"
            'Call NEWFORM(BUTTON, 82)
            Call NEWFORM(BUTTON, GSNO)
            Call disablcontls
            Call gridalign
        Else
            MsgBox ("No Records Found"), vbInformation, head
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "SELECT A.EDU_cessper,A.DIVCODE,A.SCRTYP,b.SCRDESC,b.uom,A.RATE,A.FROM_YEARMON,A.TO_YEARMON,A.ST_PER,A.SC_PER,A.BED_PER,A.IT_PER,A.ITSC_PER,A.TAX_INCL,A.EDU_CESSPER,A.HSC_CESSPER,TCS_per,ECONTCS_per,HSONTCS_per,Gst_ID FROM  IG_SCRAPRATE A,ig_scraptype B WHERE A.SCRTYP=B.SCRTYP AND A.DIVCODE=B.DIVCODE AND A.DIVCODE='" & divcode & "' AND 1=2 ", DB, adOpenStatic
            Set grdDataGrid.DataSource = adoPrimaryRS
            'Call NEWFORM(BUTTON, 82)
            Call NEWFORM(BUTTON, GSNO)
            Call gridalign
            Exit Sub
        End If
    End If
    
    If Opt = "mod" Then
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select * from ig_scraptype where scrtyp='" & Trim(Ksldesc1.Code) & "' and divcode = '" & divcode & "' ", DB, adOpenStatic, adLockBatchOptimistic
        Call bindcontls
        Call ENABLCONTLS
        grdDataGrid.Columns(0).Visible = False
        grdDataGrid.Columns(1).Width = 1000
        grdDataGrid.Columns(1).Locked = True
        grdDataGrid.Columns(2).Width = 3500.118
        grdDataGrid.Columns(3).Width = 1000
        grdDataGrid.Columns(3).Alignment = dbgRight
        grdDataGrid.Col = 2
        grdDataGrid.SetFocus
    End If
    If Opt = "del" Then
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select * from ig_scraptype where scrtyp='" & Ksldesc1.Code & "' ", DB, adOpenStatic, adLockBatchOptimistic
        Call bindcontls
        Call disablcontls
        'grdDataGrid.Columns(3).Visible = False
        'grdDataGrid.Columns(4).Visible = False
        stbar.Panels(2).Text = "Deletion"
        BUTTON(9).SetFocus
    End If


Exit Sub
query_mode_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure query_mode of Form sRate", vbInformation, head
End Sub


Private Sub ksldesc1_GotFocus()
lovok.Default = True
End Sub
Public Sub bindcontls()
On Error Resume Next

        
End Sub

Public Sub disablcontls()
On Error GoTo disablcontls_Error

    grdDataGrid.Columns(1).Locked = True
    grdDataGrid.Columns(2).Locked = True
    grdDataGrid.Columns(3).Locked = True


Exit Sub
disablcontls_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure disablcontls of Form sRate", vbInformation, head
  End Sub

Public Sub ENABLCONTLS()
On Error GoTo ENABLCONTLS_Error

    grdDataGrid.Columns(1).Locked = False
    grdDataGrid.Columns(2).Locked = False
    grdDataGrid.Columns(3).Locked = False


Exit Sub
ENABLCONTLS_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ENABLCONTLS of Form sRate", vbInformation, head
End Sub

Private Sub grdDataGrid_Error(ByVal DataError As Integer, Response As Integer)
    Response = 0
End Sub
Public Sub header(pg As Integer, c As Integer)
On Error GoTo header_Error

            Print #a, Chr(18)
            Print #a, Space(5) & Chr(27); "E"; CENTRE(divname, 85, " "); Chr(27); "F"
            Print #a, Space(73)
            Str = CStr(pdate) + Space(2)
            Print #a, Space(5) + "Scrap Listing" + Space(26 + 36) + Str + "Pg.No :" + Space(1) + Padl(CStr(pg), 3, " ") + Chr(15)
            Set Rs = New Recordset
            Rs.Open "select * from ig_scraptype a ,ig_scraprate b where a.scrtyp=b.scrtyp and a.divcode=b.divcode and a.divcode='" & divcode & "'", DB, adOpenStatic
            Print #a, Space(5) + String(118, "-")
            Print #a, Space(5) + "Code    Description                   "; Space(8); " UOM        Rate    Tax    Sur     Bed    IT   ITSur  Edu Cess  Cess"
            Print #a, Space(5) + "                                      "; Space(8); "                      %      %       %     %       %     %       %"
            Print #a, Space(5) + String(118, "-")


Exit Sub
header_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure header of Form sRate", vbInformation, head

End Sub
Public Sub gridalign()
    'CALLING THIS PROCEDURE FOR ALIGNING THE GRID
On Error GoTo gridalign_Error

    With grdDataGrid
     .Columns(1).Caption = "Code  "
     .Columns(2).Caption = "Description    "
     .Columns(3).Caption = "Unit"
     .Columns(4).Caption = "    Rate"
     .Columns(5).Caption = "From yearmon"
     .Columns(6).Caption = "To  yearmon"
     .Columns(7).Caption = "  Tax %"
     .Columns(8).Caption = "  Surcharge %"
     .Columns(9).Caption = "  B.E.D %"
     .Columns(10).Caption = " IT %"
     .Columns(11).Caption = " IT Surcharge%"
     .Columns(12).Caption = " Tax Incl"
     .Columns(13).Caption = " Edu. Cess %"
     .Columns(14).Caption = " Cess %"
     .Columns(15).Caption = " H.Sc Cess %"
     .Columns(16).Caption = " TCS %"
     .Columns(17).Caption = "Edu. Cess on TCS%"
     .Columns(18).Caption = "H.Sc Cess on TCS%"
     .Columns(19).Caption = "GST ID"
     
     .Columns(0).Visible = False
     .Columns(0).Width = 824.882
     .Columns(1).Width = 1035.213
     .Columns(2).Width = 2500
     .Columns(3).Width = 720.0001
     .Columns(4).Width = 1094.74
     .Columns(5).Width = 1024.787
     .Columns(6).Width = 989.9528
     .Columns(7).Width = 959.8111
     .Columns(8).Width = 1200
     .Columns(9).Width = 800
     .Columns(10).Width = 1005.165
     .Columns(11).Width = 1005.165
     .Columns(13).Width = 1400
     .Columns(14).Width = 800
     .Columns(15).Width = 1200
     .Columns(16).Width = 1200
     .Columns(17).Width = 1200
     .Columns(18).Width = 1200
     .Columns(19).Width = 1200
     .Columns(19).Locked = True
     '.Columns(19).Visible = False
     '.Columns(15).Locked = False
     
   '1800
     .Columns(4).NumberFormat = "#0.00"
     .Columns(10).NumberFormat = "#0.000"
    .Columns(7).NumberFormat = "#0.00"
     .Columns(8).NumberFormat = "#0.00"
     .Columns(9).NumberFormat = "#0.00"
     .Columns(10).NumberFormat = "#0.00"
     .Columns(11).NumberFormat = "#0.00"
     .Columns(13).NumberFormat = "#0.00"
     .Columns(14).NumberFormat = "#0.00"
     .Columns(15).NumberFormat = "#0.00"
     .Columns(16).NumberFormat = "#0.00"
     .Columns(17).NumberFormat = "#0.00"
     .Columns(18).NumberFormat = "#0.00"

     .Columns(4).Alignment = dbgRight
     .Columns(10).Alignment = dbgRight
     .Columns(7).Alignment = dbgRight
     .Columns(8).Alignment = dbgRight
     .Columns(9).Alignment = dbgRight
     .Columns(10).Alignment = dbgRight
     .Columns(11).Alignment = dbgRight
     .Columns(13).Alignment = dbgRight
     .Columns(14).Alignment = dbgRight
     .Columns(15).Alignment = dbgRight
     .Columns(16).Alignment = dbgRight
     .Columns(17).Alignment = dbgRight
     .Columns(18).Alignment = dbgRight
     
     .EditActive = True
     If Opt = "mod" Then
        .Columns(1).Locked = True
        .Columns(2).Locked = True
        .Columns(3).Locked = True
        .Columns(5).Locked = True
        .Columns(6).Locked = True
     End If
     
End With


Exit Sub
gridalign_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure gridalign of Form sRate", vbInformation, head
End Sub
Public Sub check()
On Error GoTo check_Error

For I = 0 To grdDataGrid.Columns.count + 2
    Debug.Print "grddatagrid.Columns(" & I & ").Width ="; grdDataGrid.Columns(I).Width
Next


Exit Sub
check_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure check of Form sRate", vbInformation, head
End Sub
