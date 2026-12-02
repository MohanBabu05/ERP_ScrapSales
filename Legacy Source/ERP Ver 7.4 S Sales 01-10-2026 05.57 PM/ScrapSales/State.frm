VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL[1].OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CFC4C9B4-8AE8-11D3-A1A8-008048DB5FA9}#1.1#0"; "listacx.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form Scrap 
   Caption         =   "Scrap Type"
   ClientHeight    =   6000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7080
   DrawWidth       =   2
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6000
   ScaleWidth      =   7080
   WindowState     =   2  'Maximized
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   10680
      Top             =   5880
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Frame Buttonframe 
      Height          =   645
      Left            =   -1
      TabIndex        =   17
      Top             =   -105
      Width           =   13530
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   13
         Left            =   5280
         Picture         =   "State.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   25
         ToolTipText     =   "Yarn Confirmation Slip"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "State.frx":0442
         Height          =   510
         Index           =   14
         Left            =   11415
         Picture         =   "State.frx":088C
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   155
         Visible         =   0   'False
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "State.frx":0ED5
         Height          =   510
         Index           =   6
         Left            =   2670
         Picture         =   "State.frx":131F
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Next Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "State.frx":166C
         Height          =   510
         Index           =   0
         Left            =   45
         Picture         =   "State.frx":1976
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Add"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "State.frx":1D09
         Height          =   510
         Index           =   5
         Left            =   2145
         Picture         =   "State.frx":2153
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "First Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "State.frx":24B8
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
         Picture         =   "State.frx":27C2
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Delete"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "State.frx":2B5E
         Height          =   510
         Index           =   1
         Left            =   570
         Picture         =   "State.frx":2E68
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Modify"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   3
         Left            =   1620
         Picture         =   "State.frx":31E2
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "List"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "State.frx":3579
         Height          =   510
         Index           =   7
         Left            =   3195
         Picture         =   "State.frx":39C3
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Previous Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "State.frx":3D13
         Height          =   510
         Index           =   11
         Left            =   5820
         Picture         =   "State.frx":415D
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Exit"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "State.frx":44F2
         Height          =   510
         Index           =   9
         Left            =   4245
         Picture         =   "State.frx":47FC
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Save"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Cancel          =   -1  'True
         CausesValidation=   0   'False
         DownPicture     =   "State.frx":4B9E
         Height          =   510
         Index           =   10
         Left            =   4770
         Picture         =   "State.frx":4EA8
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Cancel "
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "State.frx":5224
         Height          =   510
         Index           =   8
         Left            =   3720
         Picture         =   "State.frx":566E
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Last Record"
         Top             =   120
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
         Left            =   9030
         TabIndex        =   19
         Top             =   270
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
         Height          =   270
         Left            =   7605
         TabIndex        =   18
         Top             =   270
         Width           =   615
      End
   End
   Begin VB.PictureBox picStatBox 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      DrawStyle       =   2  'Dot
      DrawWidth       =   17015
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   0
      ScaleHeight     =   300
      ScaleWidth      =   7080
      TabIndex        =   12
      Top             =   5400
      Width           =   7080
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   20
      Top             =   5700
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
      Height          =   4335
      Left            =   330
      TabIndex        =   21
      Top             =   1140
      Width           =   9690
      _ExtentX        =   17092
      _ExtentY        =   7646
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   " "
      TabPicture(0)   =   "State.frx":59D0
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "grdDataGrid"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin MSDataGridLib.DataGrid grdDataGrid 
         Height          =   4065
         Left            =   135
         TabIndex        =   11
         Top             =   135
         Width           =   9420
         _ExtentX        =   16616
         _ExtentY        =   7170
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         ColumnHeaders   =   -1  'True
         ForeColor       =   8388608
         HeadLines       =   2
         RowHeight       =   18
         TabAction       =   2
         WrapCellPointer =   -1  'True
         AllowAddNew     =   -1  'True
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
   Begin VB.Frame Frame3 
      Height          =   5100
      Left            =   240
      TabIndex        =   15
      Top             =   900
      Visible         =   0   'False
      Width           =   8865
      Begin listacx.codelist ksldesc1 
         Height          =   3420
         Left            =   870
         TabIndex        =   23
         Top             =   600
         Width           =   7320
         _ExtentX        =   12912
         _ExtentY        =   6033
         caption         =   ""
      End
      Begin VB.CommandButton lovcancel 
         Caption         =   "&Cancel"
         DownPicture     =   "State.frx":59EC
         Height          =   615
         Left            =   4770
         Picture         =   "State.frx":5DCE
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   4170
         Width           =   1185
      End
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "State.frx":61A1
         Height          =   615
         Left            =   3030
         Picture         =   "State.frx":6587
         Style           =   1  'Graphical
         TabIndex        =   13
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
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap Type"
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
      TabIndex        =   16
      Top             =   560
      Width           =   1440
   End
End
Attribute VB_Name = "Scrap"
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
Dim Myxl As Excel.Application

Private Sub BUTTON_Click(Index As Integer)
On Error GoTo BUTTON_Click_Error

Select Case Index
Case 13
        Dim CrySSTyp As clsCrystal
        Set CrySSTyp = New clsCrystal
        
        Set CrySSTyp.cryRept = Cry_ScrapType_setup
        
        CrySSTyp.CrystalPrint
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
        'addition
        Screen.MousePointer = 11
        Opt = "add"
        desc.Caption = "Addition"
        DB.BeginTrans
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select divcode,scrtyp ""Code"",scrdesc ""Description"",UOM""Unit"",scrate""Rate/Unit"" ,tax ""Tax %"",from_yearmon ""From YearMonth"",to_yearmon ""To YearMonth"",HSN ""HSN Code"" from ig_scraptype WHERE DIVCODE='" & divcode & "' AND 1=2 ", DB, adOpenStatic, adLockBatchOptimistic
        Set grdDataGrid.DataSource = adoPrimaryRS
        Call gridalign
        adoPrimaryRS.AddNew
        stbar.Panels(2).Text = "Addition"
        Call adddelmod(BUTTON)
        grdDataGrid.Col = 2
        grdDataGrid.SetFocus
        Str = ""
        ST1 = "y"
        stbar.Panels(2).Text = "Enter the scrapcode maximum of 10 character"
        Screen.MousePointer = 0
Case 1
'modification
         If Record_Exists("ig_scraptype") = False Then Exit Sub
        Opt = "mod"
        desc.Caption = "Modification"
        Screen.MousePointer = 11
        stbar.Panels(2).Text = "Select Scraptype from the List"
         LookUp.clear = True
         LookUp.query = "select scrtyp as Code,scrdesc as Description from ig_scraptype where divcode='" & divcode & "'"
         LookUp.DefCol = "Description"
         LookUp.ALIGN = "1500,4500"
         LookUp.Caption = "Scrap Type Listing"
         LookUp.Show vbModal
         If LookUp.Cancel = False Then
             Set adoPrimaryRS = New Recordset
             adoPrimaryRS.Open "select divcode,scrtyp ""Code"",scrdesc ""Description"",UOM ""Unit"",scrate""Rate/Unit"" ,tax ""Tax %"",from_yearmon ""From YearMonth"",to_yearmon ""To YearMonth"",HSN ""HSN Code"" from ig_scraptype WHERE DIVCODE='" & divcode & "' AND scrtyp='" & LookUp.Fields(0) & "'", DB, adOpenStatic, adLockBatchOptimistic
            Set grdDataGrid.DataSource = adoPrimaryRS
            Call gridalign
            If Opt = "mod" Then
                grdDataGrid.Columns(2).Locked = False
                grdDataGrid.Columns(3).Locked = False
                grdDataGrid.Columns(4).Locked = False
                grdDataGrid.Columns(5).Locked = False
                grdDataGrid.Columns(6).Locked = False
                grdDataGrid.Columns(8).Locked = False
            End If
         Else
         Exit Sub
         End If
        DB.BeginTrans
        Call adddelmod(BUTTON)
        Screen.MousePointer = 0
                
Case 2
'Deletion
    'Opt = "del"
    
    If Record_Exists("ig_scraptype") = False Then Exit Sub
        Opt = "del"
        desc.Caption = "Deletion"
        Screen.MousePointer = 11
         LookUp.clear = True
         LookUp.query = "select scrtyp as code,scrdesc as description from ig_scraptype where divcode='" & divcode & "'"
         LookUp.DefCol = "Description"
         LookUp.ALIGN = "1500,4500"
         LookUp.Caption = "Scrap Type Listing"
         LookUp.Show vbModal
         If LookUp.Cancel = False Then
             Set adoPrimaryRS = New Recordset
             adoPrimaryRS.Open "select divcode,scrtyp ""Code"",scrdesc ""Description"",UOM ""Unit"",scrate""Rate/Unit"" ,tax ""Tax %"",from_yearmon ""From YearMonth"",to_yearmon ""To YearMonth"",HSN ""HSN Code"" from ig_scraptype WHERE DIVCODE='" & divcode & "' AND scrtyp='" & LookUp.Fields(0) & "'", DB, adOpenStatic, adLockBatchOptimistic
            Set grdDataGrid.DataSource = adoPrimaryRS
            Call gridalign
                If Opt = "del" Then
                For I = 0 To adoPrimaryRS.Fields.count - 1
                    grdDataGrid.Columns(I).Locked = True
                Next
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
                Print #a, Space(5) + Padr(Rs("scrtyp"), 6, " ") & Space(2); Padr(Rs("scrdesc"), 50, " "); Space(1) & Padr(Rs("UOM"), 6, " ")
                c = c + 1
                    If c > pagelen Then
                        Print #a, Space(5) + String(64, "-")
                        Print #a, Chr(12)
                        pg = pg + 1
                        c = 0
                        Call header(pg, co)
                        c = 7
                    End If
                Rs.MoveNext
            Next
            Print #a, Space(5) + String(64, "-")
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
'            If Trim(GRDDATAGRID.Columns(1).Text) = "" Then
'                MsgBox " Enter Scrap Type ", vbInformation, head
'                GRDDATAGRID.COL = 1
'                GRDDATAGRID.SetFocus
'                Exit Sub
'            End If

            If Trim(grdDataGrid.Columns(2).Text) = "" Then
                adoPrimaryRS.Delete
            End If
            If Trim(grdDataGrid.Columns(2).Text) = "" Then
                MsgBox " Enter Scrap Description ", vbInformation, head
                grdDataGrid.Col = 2
                grdDataGrid.SetFocus
                Exit Sub
            End If
            
            If Trim(grdDataGrid.Columns("HSN Code").Text) = "" Then
                MsgBox " Enter HSN Code ", vbInformation, head
                grdDataGrid.Col = 8
                grdDataGrid.SetFocus
                Exit Sub
            End If
            
            If Len(grdDataGrid.Columns("HSN Code").Text) <> 6 And Len(grdDataGrid.Columns("HSN Code").Text) <> 8 Then
                   MsgBox "HSN Code should be 6 or 8 digits.", vbInformation, head
                   grdDataGrid.Col = 8 ' Set the column to the HSN Code column
                   grdDataGrid.SetFocus ' Set focus to the grid
                   Exit Sub ' Exit the subroutine
            End If
            
            adoPrimaryRS("unit") = grdDataGrid.Columns(3).Text
            If adoPrimaryRS.RecordCount = 1 And grdDataGrid.Columns(3).Text = "" And grdDataGrid.Columns(3).Text = "" Then
                MsgBox " Enter Unit", vbInformation, head
                grdDataGrid.Col = 3
                grdDataGrid.SetFocus
                Exit Sub
            End If
            
            Set Rshn = New Recordset
            Rshn.Open "Select * from IG_HSNCODE where code='" & Trim(grdDataGrid.Columns(8).Text) & "'", DB, adOpenStatic, adLockReadOnly

            ' Check if the HSN Code exists in the database
            If Rshn.EOF Then
                MsgBox "Please check the HSN Code. The entered code does not exist in the HSN Setup.", vbInformation, head
                grdDataGrid.Col = 8 ' Set the column to the HSN Code column
                grdDataGrid.SetFocus ' Set focus to the grid
                Exit Sub ' Exit the subroutine
            End If

            
            
        adoPrimaryRS.MoveNext
    Loop
        End If


        
        Screen.MousePointer = 11

        If Opt = "add" Then
            ST1 = "n"
             Opt = ""
            adoPrimaryRS.MoveFirst
            Set Rs = New Recordset
            Rs.Open "select ISNULL(max(substrING(scrtyp,2,5)),0)+1 from ig_scraptype where divcode='" & divcode & "'", DB, adOpenStatic
            Sno = Rs(0)
            
            Do While Not adoPrimaryRS.EOF
                If Trim(grdDataGrid.Columns(2).Text) = "" Then
                    adoPrimaryRS.Delete
                Else
                    Scode = "S" & Padl(Sno, 5, 0)
                    DB.Execute "insert into ig_scraptype(divcode,scrtyp,scrdesc,uom,scrate,tax,from_yearmon,to_yearmon,hsn) values('" & divcode & "','" & Scode & "','" & grdDataGrid.Columns(2).Text & "','" & grdDataGrid.Columns(3).Text & "'," & IIf(grdDataGrid.Columns(4).Text = "", 0, grdDataGrid.Columns(4)) & "," & IIf(grdDataGrid.Columns(5).Text = "", 0, grdDataGrid.Columns(5).Text) & "," & IIf(grdDataGrid.Columns(6).Text = "", 0, grdDataGrid.Columns(6).Text) & "," & IIf(grdDataGrid.Columns(7).Text = "", 0, grdDataGrid.Columns(7).Text) & ",'" & Trim(grdDataGrid.Columns(8).Text) & "')"
                    Sno = Sno + 1
                End If
                adoPrimaryRS.MoveNext
            Loop
            Opt = "add"
        stbar.Panels(2).Text = "Record Saved Successfully"
        'adoPrimaryRS.UpdateBatch adAffectAll
        DB.CommitTrans
        Screen.MousePointer = 0
        MsgBox "Record Saved Successfully", vbInformation, head
        Call QUERY_MODE
        Exit Sub
        End If

        If Opt = "mod" Then
        
           adoPrimaryRS.MoveFirst
        Do While Not adoPrimaryRS.EOF


            If Trim(grdDataGrid.Columns(2).Text) = "" Then
                adoPrimaryRS.Delete
            End If
            If Trim(grdDataGrid.Columns(2).Text) = "" Then
                MsgBox " Enter Scrap Description ", vbInformation, head
                grdDataGrid.Col = 2
                grdDataGrid.SetFocus
                Exit Sub
            End If
            
            
            If Trim(grdDataGrid.Columns("HSN Code").Text) = "" Then
                MsgBox " Enter HSN Code ", vbInformation, head
                grdDataGrid.Col = 8
                grdDataGrid.SetFocus
                Exit Sub
            End If
            
            If Len(grdDataGrid.Columns("HSN Code").Text) <> 6 And Len(grdDataGrid.Columns("HSN Code").Text) <> 8 Then
                   MsgBox "HSN Code should be 6 or 8 digits.", vbInformation, head
                   grdDataGrid.Col = 8 ' Set the column to the HSN Code column
                   grdDataGrid.SetFocus ' Set focus to the grid
                   Exit Sub ' Exit the subroutine
            End If
            
              Set Rshn = New Recordset
            Rshn.Open "Select * from IG_HSNCODE where code='" & Trim(grdDataGrid.Columns(8).Text) & "'", DB, adOpenStatic, adLockReadOnly

            ' Check if the HSN Code exists in the database
            If Rshn.EOF Then
                MsgBox "Please check the HSN Code. The entered code does not exist in the HSN Setup.", vbInformation, head
                grdDataGrid.Col = 8 ' Set the column to the HSN Code column
                grdDataGrid.SetFocus ' Set focus to the grid
                Exit Sub ' Exit the subroutine
            End If
            
            adoPrimaryRS.MoveNext
         Loop
        
        
            adoPrimaryRS.MoveFirst
            Do While Not adoPrimaryRS.EOF
            DB.Execute "update ig_scraptype set  hsn='" & grdDataGrid.Columns(8).Text & "' ,scrdesc='" & grdDataGrid.Columns(2).Text & "',uom='" & grdDataGrid.Columns(3).Text & "',scrate='" & grdDataGrid.Columns(4).Text & "',tax='" & grdDataGrid.Columns(5).Text & "',from_yearmon='" & grdDataGrid.Columns(6).Text & "',to_yearmon='" & grdDataGrid.Columns(6).Text & "' where divcode='" & divcode & "' and scrtyp='" & grdDataGrid.Columns(1).Text & "'", a
            adoPrimaryRS.MoveNext
            Loop
            On Error Resume Next
            adoPrimaryRS.UpdateBatch adAffectAllChapters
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
                 DB.Execute ("delete from ig_scraptype where scrtyp='" & grdDataGrid.Columns(1).Text & "' and divcode = '" & divcode & "'")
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
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure BUTTON_Click of Form Scrap", vbInformation, head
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

Private Sub grddatagrid_AfterColUpdate(ByVal ColIndex As Integer)
On Error Resume Next
Dim Rs As Recordset
If ColIndex = 2 Then
    If grdDataGrid.Columns(2).Text = Empty Or grdDataGrid.Columns(2).Text = "" Then
        stbar.Panels(2).Text = "Description should not repeat"
    Else
        Set Rs = New Recordset
        Rs.Open "select 'X'  from IG_scraptype where scrdesc= '" & Trim(grdDataGrid.Columns(2).Text) & "' and divcode='" & divcode & "'", DB, adOpenStatic, adLockBatchOptimistic
        If Not Rs.BOF Then
            stbar.Panels(2).Text = "Description should not repeat"
            SendKeys ("{delete}")
            grdDataGrid.Col = 0
            grdDataGrid.SetFocus
            st = "A"
            Exit Sub
        End If
        Code = Trim(grdDataGrid.Columns(2).Text)
        a = adoPrimaryRS.AbsolutePosition
        adoPrimaryRS.MoveFirst
        For I = 1 To adoPrimaryRS.RecordCount
            If Val(a) <> I Then
            If Code = Trim(adoPrimaryRS(2).value) Then
                stbar.Panels(2).Text = "Description should not repeat"
                adoPrimaryRS.AbsolutePosition = a
                SendKeys ("{delete}")
                grdDataGrid.Col = 1
                grdDataGrid.SetFocus
                st = "A"
                Opt = "add"
                Exit Sub
            End If
            End If
            If I <> adoPrimaryRS.RecordCount Then
                adoPrimaryRS.MoveNext
            End If
        Next I
    End If
End If
End Sub

Private Sub GRDDATAGRID_GotFocus()
On Error GoTo GRDDATAGRID_GotFocus_Error

Select Case grdDataGrid.Col
Case 1
 
Case 2

'If Trim((grdDataGrid.Columns(1).Text)) = "" Then
'    MsgBox "ScrapType cannot be empty", vbInformation, head
'    grdDataGrid.COL = 1
'    grdDataGrid.SetFocus
' End If
 
End Select


Exit Sub
GRDDATAGRID_GotFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure grdDataGrid_GotFocus of Form Scrap", vbInformation, head
End Sub
Private Sub grddatagrid_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo grddatagrid_KeyDown_Error

If (Opt = "add" Or Opt = "mod") And grdDataGrid.Col = 5 Then
    Frame3.Visible = True
    Frame3.ZOrder
    listlb.Caption = "TaxCode Listing"
    Ksldesc1.conn = connectstring
    Ksldesc1.table = "ig_tax"
    Ksldesc1.listfield1 = "tax_code"
    Ksldesc1.listfield2 = "description"
    Ksldesc1.SetFocus
    Exit Sub
End If
    If grdDataGrid.Col = 1 And (KeyCode = 9 Or KeyCode = 13) Then
            stbar.Panels(2).Text = "Enter the scrap Name"
    End If


    If grdDataGrid.Col = 2 And (KeyCode = 9 Or KeyCode = 13) Then
            stbar.Panels(2).Text = "Enter the unit of Measurments"
    End If
   
  ''  If GRDDATAGRID.COL = 3 And (adoPrimaryRS.RecordCount = adoPrimaryRS.AbsolutePosition) And (GRDDATAGRID.Columns(3).Text) <> "" Then
  
  If grdDataGrid.Col = 3 And (KeyCode = 9 Or KeyCode = 13) Then
        If Trim(grdDataGrid.Columns(1).Text) <> "" And Trim(grdDataGrid.Columns(2).Text) <> "" And Trim(grdDataGrid.Columns(3).Text) <> "" Then
            If adoPrimaryRS.AbsolutePosition = adoPrimaryRS.RecordCount Then
'                adoPrimaryRS.AddNew
'                GrdDatagrid.Col = 1
'                GrdDatagrid.SetFocus
'                stbar.Panels(2).Text = "Enter the Scrap Code"
'                Exit Sub
            End If
        Else
            grdDataGrid.Col = 3
            grdDataGrid.SetFocus
            stbar.Panels(2).Text = "Enter the unit of Measurments"
        End If
    End If
    
    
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
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure GRDDATAGRID_KeyDown of Form Scrap", vbInformation, head
End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)
On Error GoTo GrdDatagrid_KeyPress_Error

If KeyAscii <> 9 Then
If (Opt = "add" Or Opt = "mod") Then
    If Opt = "add" Or Opt = "mod" Then
            If grdDataGrid.Col = 2 Then: Call ToAlphanum(grdDataGrid, 300, KeyAscii): Call ToUpCase(grdDataGrid, KeyAscii, 300)
            If grdDataGrid.Col = 3 Then: Call ToAlphanum(grdDataGrid, 5, KeyAscii): Call ToUpCase(grdDataGrid, KeyAscii, 5)
            If grdDataGrid.Col = 1 Then: Call ToAlphanum(grdDataGrid, 10, KeyAscii): Call ToUpCase(grdDataGrid, KeyAscii, 10)
    End If
End If
End If


Exit Sub
GrdDatagrid_KeyPress_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure GRDDATAGRID_KeyPress of Form Scrap", vbInformation, head
End Sub

Private Sub grdDataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error Resume Next

If Opt = "add" Or Opt = "mod" Then
        
        If grdDataGrid.Col = 8 Then
            Set RsGrid = New Recordset
            RsGrid.Open "Select code from IG_HSNCODE where code ='" & grdDataGrid.Columns("HSN Code") & "' and 1=2", DB
            If RsGrid.RecordCount = 0 Then
            
                LookUp.clear = True
                LookUp.query = "SELECT CODE ""HSN CODE"",DESCRIPTION FROM IG_HSNCODE "
                LookUp.ALIGN = "1000,3000"
                LookUp.Caption = "HSN CODE LISTING"
                LookUp.DefCol = "DESCRIPTION"
                LookUp.Show vbModal
                If LookUp.Cancel = False Then
                        Buttonframe.Enabled = True
                        grdDataGrid.Columns("HSN Code").Locked = False
                        grdDataGrid.Columns("HSN Code").Text = LookUp.Fields(0)
                        grdDataGrid.Columns("HSN Code").Locked = True
                        grdDataGrid.Columns("HSN Code").Text = LookUp.Fields(0)
                        
                            If adoPrimaryRS.AbsolutePosition = adoPrimaryRS.RecordCount Then
                                If Opt = "add" Then
                                    adoPrimaryRS.AddNew
                                End If
                                grdDataGrid.Col = 1
                                grdDataGrid.SetFocus
                            End If
                        
                        stbar.Panels(2).Text = "Enter the Scrap Code"
                        LookUp.clear = True
                        Exit Sub
                Else
                    grdDataGrid.Col = 8
                    grdDataGrid.SetFocus
                    Buttonframe.Enabled = True
                    Cancel = True
                End If
            Else
                Buttonframe.Enabled = True
                grdDataGrid.Columns("HSN Code").Locked = False
                grdDataGrid.Columns("HSN Code").Text = RsGrid(0)
                grdDataGrid.Columns("HSN Code").Locked = True
                grdDataGrid.Columns("HSN Code").Text = RsGrid(0)
                
                If adoPrimaryRS.AbsolutePosition = adoPrimaryRS.RecordCount Then
                    If Opt = "add" Then
                        adoPrimaryRS.AddNew
                    End If
                    grdDataGrid.Col = 1
                    grdDataGrid.SetFocus
                End If
                
                stbar.Panels(2).Text = "Enter the Scrap Code"
                LookUp.clear = True
                Exit Sub
            End If
        End If
If grdDataGrid.Col = 3 Then
  LookUp.clear = True
                        LookUp.query = "SELECT unitcode,unitname FROM in_unit"
                        LookUp.ALIGN = "1000,3000"
                        LookUp.Caption = "UNIT CODE LISTING"
                        LookUp.DefCol = "unitname"
                        LookUp.Show vbModal
                        If LookUp.Cancel = False Then
                            Buttonframe.Enabled = True
                            grdDataGrid.Columns("Unit").Locked = False
                            grdDataGrid.Columns("Unit").Text = LookUp.Fields(0)
                            grdDataGrid.Columns("Unit").Locked = True
                            'grdDataGrid.Columns("HSN Code").Text = LookUp.Fields(0)
'                            If adoPrimaryRS.AbsolutePosition = adoPrimaryRS.RecordCount Then
'                             adoPrimaryRS.AddNew
'                            grdDataGrid.Col = 8
'                            grdDataGrid.SetFocus
'                            End If
                            stbar.Panels(2).Text = "Enter the HSN Code"
                            
                            LookUp.clear = True
                            Exit Sub
                        Else
                            Buttonframe.Enabled = True
             
                            Cancel = True
                        End If
    
End If
End If
   
End Sub

Private Sub lovok_Click()
On Error GoTo lovok_Click_Error

Frame3.Visible = False
    Buttonframe.Enabled = True
    SSTab1.Visible = True
    If Opt = "add" Or Opt = "mod" Or Opt = "del" Then
        Select Case Ksldesc1.listfield2
        Case "scrtyp as code"
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "select divcode,scrtyp ""Code"",scrdesc ""Description"",UOM ""Unit"",scrate""Rate/Unit"" ,tax ""Tax %"",from_yearmon ""From YearMonth"",to_yearmon ""To YearMonth"",HSN ""HSN Code"" from ig_scraptype WHERE DIVCODE='" & divcode & "' AND scrtyp='" & Ksldesc1.Description & "'", DB, adOpenStatic, adLockBatchOptimistic
            Set grdDataGrid.DataSource = adoPrimaryRS
            Call gridalign
            If Opt = "mod" Then
                grdDataGrid.Columns(2).Locked = False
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
            
        Case "tax_code"
             grdDataGrid.Columns(5).Text = Ksldesc1.Code
             grdDataGrid.Col = 6
             grdDataGrid.SetFocus
             Exit Sub
        End Select
        
    End If


Exit Sub
lovok_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovok_Click of Form Scrap", vbInformation, head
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
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form Scrap", vbInformation, head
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
        adoPrimaryRS.Open "select divcode,scrtyp ""Code"",scrdesc ""Description"",uom""Unit"",scrate""Rate/Unit"" ,tax ""Tax %"",from_yearmon ""From YearMonth"",to_yearmon ""To YearMonth"",HSN ""HSN Code"" from ig_scraptype WHERE DIVCODE='" & divcode & "' ORDER BY scrtyp", DB, adOpenStatic
        If adoPrimaryRS.RecordCount > 0 Then
            Set grdDataGrid.DataSource = adoPrimaryRS
            desc.Caption = "Query"
            'Call NEWFORM(BUTTON, 82)
            Call NEWFORM(BUTTON, GSNO)
            Call disablcontls
            Call gridalign
        Else
            MsgBox ("No Records Found"), vbInformation, head
            'Call NEWFORM(BUTTON, 82)
            Call NEWFORM(BUTTON, GSNO)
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
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure query_mode of Form Scrap", vbInformation, head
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
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure disablcontls of Form Scrap", vbInformation, head
  End Sub

Public Sub ENABLCONTLS()
On Error GoTo ENABLCONTLS_Error

    grdDataGrid.Columns(1).Locked = False
    grdDataGrid.Columns(2).Locked = False
    grdDataGrid.Columns(3).Locked = False


Exit Sub
ENABLCONTLS_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ENABLCONTLS of Form Scrap", vbInformation, head
End Sub

Private Sub grdDataGrid_Error(ByVal DataError As Integer, Response As Integer)
    Response = 0
End Sub
Public Sub header(pg As Integer, c As Integer)
On Error GoTo header_Error

            Print #a, Chr(18)
            Print #a, Space(5) & Chr(27); "E"; CENTRE(divname, 64, " "); Chr(27); "F"
            Print #a, Space(73)
            Str = CStr(pdate) + Space(2)
            Print #a, Space(5) + "Scrap Listing" + Space(26) + Str + "Pg.No :" + Space(1) + Padl(CStr(pg), 3, " ")
            Set Rs = New Recordset
            Rs.Open "select * from ig_scraptype", DB, adOpenStatic
            Print #a, Space(5) + String(64, "-")
            Print #a, Space(5) + "Code    Description                   "; Space(20); " UOM    "
            Print #a, Space(5) + String(64, "-")


Exit Sub
header_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure header of Form Scrap", vbInformation, head

End Sub
Public Sub gridalign()
    'CALLING THIS PROCEDURE FOR ALIGNING THE GRID
On Error GoTo gridalign_Error

    grdDataGrid.Columns(0).Width = 0        'divcode
    grdDataGrid.Columns(0).Visible = False
    grdDataGrid.Columns(2).Width = 2954.835
    grdDataGrid.Columns(3).Width = 840.189
    
       grdDataGrid.Columns(8).Width = 1500
    For I = 4 To 7
        grdDataGrid.Columns(I).Width = 0
        grdDataGrid.Columns(I).Visible = False
    Next
    grdDataGrid.Columns(3).Visible = True
    grdDataGrid.Columns(2).Width = 5645.071
    grdDataGrid.Columns(1).Locked = True

Exit Sub
gridalign_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure gridalign of Form Scrap", vbInformation, head
End Sub

Private Sub excelrecdate()

        Set XLSheet = Myxl.ActiveSheet
        
        Myxl.Caption = "Customer List"
   
        Set RSnew = New Recordset
        RSnew.Open "SELECT div_printname,DIV_UNITNAME FROM PP_DIVMAS WHERE DIVCODE='" & divcode & "'", DB

        XLSheet.Cells(1, 1).value = ""
        XLSheet.Range("A1", "F1").MergeCells = True
        With XLSheet.Range("A1").Font
        .Bold = True
        .Size = 12
        .Color = vbBlue
        End With
        

        XLSheet.Cells(2, 5).value = "Customer List"

        XLSheet.Range("A2", "F2").MergeCells = True
        With XLSheet.Range("A2", "F2").Font
        .Bold = True
        .Size = 12
        .Color = vbBlue
        End With


Set rs1 = New Recordset


    On Error Resume Next
               

        Set Rs = New Recordset
                
        Rs.Open "exec  KSP_EXCELSCRAPTYPESSALES '" & divcode & "'", DB, adOpenKeyset, adLockReadOnly
                
        If Not Rs.EOF Then
          co = 3

                XLSheet.Cells(co, 1).value = " S.No. "
                XLSheet.Cells(co, 2).value = " Scrap Type "
                XLSheet.Cells(co, 3).value = " Scrap Description "
                XLSheet.Cells(co, 4).value = " Unit of Measure "
                XLSheet.Cells(co, 5).value = " HSN Code "
                XLSheet.Cells(co, 6).value = " Scrap Rate "
                
                
                m_ROW = XLSheet.UsedRange.Rows.count
                lr = "A" & m_ROW
                HR = "F" & m_ROW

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
            XLSheet.Cells(Max, 2) = Rs.Fields("scrtyp")
            XLSheet.Cells(Max, 3) = Rs.Fields("scrdesc")
            XLSheet.Cells(Max, 4) = Rs.Fields("uom")
            XLSheet.Cells(Max, 5) = Rs.Fields("hsn")
            XLSheet.Cells(Max, 6) = Rs.Fields("scrate")
                        
            
           m = XLSheet.UsedRange.Rows.count

                m_ROW = XLSheet.UsedRange.Rows.count
                MR = "M" & m_ROW
                Rs.MoveNext
                m_ROW = XLSheet.UsedRange.Rows.count

                m_ROW = XLSheet.UsedRange.Rows.count
                m = XLSheet.UsedRange.Rows.count
              
                lr = "A" & m_ROW
                HR = "F" & m_ROW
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
                 HR = "F" & m_ROW
                 
               
                XLSheet.Columns.AutoFit
                XLSheet.Rows.AutoFit

                m_ROW = XLSheet.UsedRange.Rows.count
                
                lr = "A" & 1
                HR = "F" & m_ROW
                
              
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
        RSnew.Open "SELECT div_printname,DIV_UNITNAME FROM PP_DIVMAS WHERE DIVCODE='" & divcode & "'", DB
        XLSheet.Cells(1, 1).value = " " & RSnew(0) & "   "
        XLSheet.Range("A1", "F1").HorizontalAlignment = Excel.xlCenter
        XLSheet.Range("A1", "F1").MergeCells = True
        With XLSheet.Range("A1", "F1").Font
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






