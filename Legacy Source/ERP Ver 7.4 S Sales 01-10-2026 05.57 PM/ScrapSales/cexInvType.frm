VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL[1].OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{93E07915-5FBB-11D5-87AB-00C0A8562C82}#1.0#0"; "KSLDESC.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form CexInvType 
   Caption         =   "CEX Invoice Type"
   ClientHeight    =   4545
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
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
   Begin VB.Frame Buttonframe 
      Height          =   645
      Left            =   0
      TabIndex        =   4
      Top             =   -90
      Width           =   11850
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   13
         Left            =   5280
         Picture         =   "cexInvType.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "Crystal (Ctrl Y)"
         Top             =   120
         Width           =   510
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "cexInvType.frx":0442
         Height          =   510
         Index           =   8
         Left            =   3720
         Picture         =   "cexInvType.frx":088C
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Last Record (Ctrl E)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Cancel          =   -1  'True
         CausesValidation=   0   'False
         DownPicture     =   "cexInvType.frx":0BEE
         Height          =   510
         Index           =   10
         Left            =   4770
         Picture         =   "cexInvType.frx":0EF8
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Cancel (Ctrl Z) "
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "cexInvType.frx":1274
         Height          =   510
         Index           =   9
         Left            =   4245
         Picture         =   "cexInvType.frx":157E
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Save (Ctrl S)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "cexInvType.frx":1920
         Height          =   510
         Index           =   11
         Left            =   5775
         Picture         =   "cexInvType.frx":1D6A
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Exit (Ctrl Q)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "cexInvType.frx":20FF
         Height          =   510
         Index           =   7
         Left            =   3195
         Picture         =   "cexInvType.frx":2549
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Previous Record (Ctrl O)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   3
         Left            =   1620
         Picture         =   "cexInvType.frx":2899
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "List (Ctrl L)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "cexInvType.frx":2C30
         Height          =   510
         Index           =   1
         Left            =   570
         Picture         =   "cexInvType.frx":2F3A
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Modify (Ctrl M)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "cexInvType.frx":32B4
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
         Picture         =   "cexInvType.frx":35BE
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Delete (Ctrl -)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "cexInvType.frx":395A
         Height          =   510
         Index           =   5
         Left            =   2145
         Picture         =   "cexInvType.frx":3DA4
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "First Record (Ctrl F)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "cexInvType.frx":4109
         Height          =   510
         Index           =   0
         Left            =   45
         Picture         =   "cexInvType.frx":4413
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Add (Ctrl +)"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "cexInvType.frx":47A6
         Height          =   510
         Index           =   6
         Left            =   2670
         Picture         =   "cexInvType.frx":4BF0
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Next Record (Ctrl N)"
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
         Left            =   7695
         TabIndex        =   16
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
         Left            =   9225
         TabIndex        =   15
         Top             =   270
         Width           =   630
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   17
      Top             =   4245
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
      Height          =   2505
      Left            =   1560
      TabIndex        =   18
      Top             =   1440
      Width           =   6825
      _ExtentX        =   12039
      _ExtentY        =   4419
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   " "
      TabPicture(0)   =   "cexInvType.frx":4F3D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame Frame1 
         Height          =   2310
         Index           =   0
         Left            =   120
         TabIndex        =   19
         Top             =   60
         Width           =   6585
         Begin VB.ComboBox Combo1 
            Height          =   315
            ItemData        =   "cexInvType.frx":4F59
            Left            =   1710
            List            =   "cexInvType.frx":4F69
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   1650
            Width           =   1335
         End
         Begin VB.TextBox txtFields1 
            DataField       =   "DESCRIPTION"
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   1
            Left            =   1710
            MaxLength       =   25
            TabIndex        =   13
            Top             =   1035
            Width           =   4305
         End
         Begin VB.TextBox txtFields1 
            DataField       =   "CEX_INVTYPE"
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   0
            Left            =   1710
            MaxLength       =   2
            TabIndex        =   12
            Top             =   480
            Width           =   585
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Product Category "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   315
            TabIndex        =   23
            Top             =   1695
            Width           =   1275
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Description"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   315
            TabIndex        =   22
            Top             =   1080
            Width           =   795
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Invoice Type"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   315
            TabIndex        =   21
            Top             =   525
            Width           =   930
         End
      End
   End
   Begin VB.Frame Frame3 
      Height          =   5100
      Left            =   1080
      TabIndex        =   24
      Top             =   1440
      Visible         =   0   'False
      Width           =   8865
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "cexInvType.frx":4F9C
         Height          =   615
         Left            =   3000
         Picture         =   "cexInvType.frx":5382
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   4200
         Width           =   1185
      End
      Begin VB.CommandButton lovcancel 
         Caption         =   "&Cancel"
         DownPicture     =   "cexInvType.frx":5748
         Height          =   615
         Left            =   4740
         Picture         =   "cexInvType.frx":5B2A
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   4200
         Width           =   1185
      End
      Begin KSLDESCOCX.Ksldesc Ksldesc1 
         Height          =   3615
         Left            =   840
         TabIndex        =   28
         Top             =   480
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   6376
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
         Left            =   0
         TabIndex        =   25
         Top             =   120
         Width           =   8865
      End
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CEX Invoice Type"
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
      TabIndex        =   20
      Top             =   885
      Width           =   2295
   End
End
Attribute VB_Name = "CexInvType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim WithEvents shiftRS As Recordset
Attribute shiftRS.VB_VarHelpID = -1
Dim DB As Connection
Dim Opt, Str As String
Dim a As Integer
Dim Rs, rs1 As New Recordset
Dim rsCommand1 As New Recordset
Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error GoTo adoPrimaryRS_MoveComplete_Error

   If Opt = " " Then
             stbar.Panels(2).Text = "Record of " & adoPrimaryRS.AbsolutePosition & "   of  " & adoPrimaryRS.RecordCount
       If Not (adoPrimaryRS.EOF Or adoPrimaryRS.BOF) Then
              If adoPrimaryRS("PRODUCT_CAT") = "S" Then
                Combo1.ListIndex = 2
              ElseIf adoPrimaryRS("PRODUCT_CAT") = "C" Then
                 Combo1.ListIndex = 0
              ElseIf adoPrimaryRS("PRODUCT_CAT") = "A" Then
                 Combo1.ListIndex = 3
              Else
                 Combo1.ListIndex = 1
              End If
        End If
   End If

Exit Sub
adoPrimaryRS_MoveComplete_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure adoPrimaryRS_MoveComplete of Form CexInvType", vbInformation, head
End Sub
Private Sub BUTTON_Click(Index As Integer)
    


   On Error GoTo BUTTON_Click_Error

  Select Case Index
  Case 13
            Dim clsCryRpttax As New clsCrystal
        
          Set clsCryRpttax.cryRept = Cry_CexInvoiceType_Setup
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
  Case 0
         ' Addition
         
            Opt = "add"
            desc.Caption = "Addition"
            stbar.Panels(2).Text = "Addition"
            Screen.MousePointer = 11
            ' On Error GoTo ErrLabel
            DB.BeginTrans
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "select divcode,CEX_INVTYPE,description,PRODUCT_CAT,user_id,entdate FROM IG_Cexinvtype where divcode = '" & divcode & "' and 1=2", DB, adOpenStatic, adLockOptimistic
            Call ENABLCONTLS
            Call bindcontls
            adoPrimaryRS.AddNew
            Call adddelmod(BUTTON)
            txtFields1(0).SetFocus
            Screen.MousePointer = 0
 
 Case 1
            ' Modification
              If Record_Exists("IG_Cexinvtype WHERE DIVCODE='" & divcode & "'") = False Then Exit Sub
                
              Opt = "mod"
              desc.Caption = "Modification"
              stbar.Panels(2).Text = "Modification"
'              Screen.MousePointer = 11
'              SSTab1.Visible = False
'
              DB.BeginTrans
'
'              Frame3.ZOrder
'              Frame3.Visible = True
              ''Buttonframe.Enabled = False
'              listlb.Caption = "Central Excise Invoice Type Listing"
'              Ksldesc1.conn = connectstring
'              Ksldesc1.Table = "IG_Cexinvtype WHERE DIVCODE='" & divcode & "'"
'              Ksldesc1.listfield1 = "CEX_INVTYPE"
'              Ksldesc1.listfield2 = "DESCRIPTION"
'              Ksldesc1.SetFocus
              stbar.Panels(2).Text = "Select Invoice Type  from the List"
              Call adddelmod(BUTTON)
            'Frame1.Enabled = True
              Call ENABLCONTLS
              Call MODLOOKUP
              
              Screen.MousePointer = 0
        
    
 
 Case 2
             'Deletion
              If Record_Exists("IG_Cexinvtype WHERE DIVCODE='" & divcode & "'") = False Then Exit Sub
              Opt = "del"
              desc.Caption = "Deletion"
'              Screen.MousePointer = 11
'              SSTab1.Visible = False
'              Frame3.ZOrder
'              Frame3.Visible = True
              ''Buttonframe.Enabled = False
'              listlb.Caption = "Central Excise Invoice Type Listing"
'              Ksldesc1.conn = connectstring
'              Ksldesc1.Table = "IG_Cexinvtype WHERE DIVCODE='" & divcode & "'"
'              Ksldesc1.listfield1 = "CEX_INVTYPE"
'              Ksldesc1.listfield2 = "DESCRIPTION"
              'Ksldesc1.SetFocus
        
              stbar.Panels(2).Text = "Select Invoice Type From the List"
              DB.BeginTrans
              Call adddelmod(BUTTON)
              Call MODLOOKUP
              Screen.MousePointer = 0
'ErrLabel:         MsgBox "The Error is :" & Err.Description

 Case 3
    If Record_Exists("IG_Cexinvtype WHERE DIVCODE='" & divcode & "'") = False Then Exit Sub
        Dim h As Integer
        Dim pg As Integer
        Dim c As Integer
         Set rep = New Report.ReportView
         a = FreeFile
        ' Open "c:\CEXINVTList.txt" For Output As #a
         Open KALFOLDERDATA & "\CEXINVTList.TXT" For Output As #a
         
         Call CEXHeader(pg, h)
            h = 0
            pg = 0
            pg = pg + 1
          Set Rs = New Recordset
          Rs.Open "select Cex_invtype,description,case product_cat when 'c' then 'Cotton Yarn' when 'n' then 'NSCY Yarn' when 's' then 'CSY Yarn' else 'Any' end Product_cat   from ig_cexinvtype where divcode = '" & divcode & "'", DB, adOpenStatic, adLockOptimistic
          If Rs.BOF Then
          MsgBox "No records Found", vbInformation, head
          Close #f
          Exit Sub
          End If
          
          For I = 1 To Rs.RecordCount
                Print #a, Space(5) & Padr(CStr(Rs(0)), 15, " ") & Padr(CStr(Rs(1)), 26, " ") & Padr(CStr(Rs(2)), 16, " ")
                h = h + 1
                   If h > pagelen Then
                    pg = pg + 1
                    Call CEXHeader(CInt(pg), h)
                    h = 0
                End If
                Rs.MoveNext
          Next
'          Print #a,
          Print #a, Space(5) + String(75, "-")
          Print #a, Chr(12)
      Close #a
'      Open "c:\CEXINVTList.bat" For Output As #a
'      Print #a, "cd\"
'      Print #a, "c:"
'      Print #a, "cd\"
'      Print #a, "CEXINVTLIST.TXT > prn"
'    Close #a
'    REP.txtfile = "c:\CEXINVTList.txt"
'    REP.Batfile = "c:\CEXINVTList.bat"

    a = FreeFile
    Call KALBATPROCESS("CEXINVTList")
        
        
        
        
Case 5

      ' First
            desc.Caption = "Query"
            On Error GoTo GoFirstError
            adoPrimaryRS.MoveFirst
            stbar.Panels(2).Text = "First record"
            Call FIR(BUTTON)
   Exit Sub

GoFirstError:
        
 Case 6
  
        'next
            desc.Caption = "Query"
            On Error GoTo GoNextError
        If Not adoPrimaryRS.EOF Then
            adoPrimaryRS.MoveNext
            stbar.Panels(2).Text = "Record No :" & adoPrimaryRS.AbsolutePosition & "   of  " & adoPrimaryRS.RecordCount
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

    Case 7
        'previous
            desc.Caption = "Query"
         On Error GoTo GoPrevError
        If Not adoPrimaryRS.BOF Then
               adoPrimaryRS.MovePrevious
               stbar.Panels(2).Text = "Record No :" & adoPrimaryRS.AbsolutePosition & "   of  " & adoPrimaryRS.RecordCount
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


  Case 8
        
        'last
            desc.Caption = "Query"
        On Error GoTo GoLastError
            adoPrimaryRS.MoveLast
            stbar.Panels(2).Text = "Last Record"
        Call las(BUTTON)
        Exit Sub

GoLastError:

         
  Case 9
  
       'Save
       ' On Error GoTo saveError
            Screen.MousePointer = 11
        If Opt = "add" Then
           Screen.MousePointer = 11
        If Opt = "add" Or Opt = "mod" Then
            If txtFields1(0).Text = "" Then
                MsgBox "Please Enter Invoice Type", vbInformation, head
                stbar.Panels(2).Text = "Please enter the CountryCode"
                txtFields1(0).SetFocus
                Screen.MousePointer = 0
             Exit Sub
            ElseIf txtFields1(1).Text = "" Then
                   MsgBox "Please Enter Description", vbInformation, head
                   txtFields1(1).SetFocus
                   Screen.MousePointer = 0
             Exit Sub
           End If
           If Combo1.Text = " " Then
              MsgBox "Please Enter Product Category", vbInformation, head
              Combo1.SetFocus
              Screen.MousePointer = 0
           End If
           If Combo1.Text = "C-Cotton Yarn" Then
               adoPrimaryRS("Product_cat") = "C"
           ElseIf Combo1.Text = "N-NCSY Yarn" Then
               adoPrimaryRS("Product_cat") = "N"
           ElseIf Combo1.Text = "A-Any" Then
               adoPrimaryRS("Product_cat") = "A"
           Else
               adoPrimaryRS("Product_cat") = "S"
           End If
    End If
    On Error Resume Next
              adoPrimaryRS("divcode") = divcode
              adoPrimaryRS("user_id") = usrid
              adoPrimaryRS("entdate") = Format(Date, "yyyy-mm-dd")
              adoPrimaryRS.UpdateBatch adAffectAllChapters
              'db.Execute ("INSERT INTO IG_DOCCONTROL VALUES('" & divcode & "','" & YearNo & "','E','" & txtFields1(0).Text & "','" & txtFields1(1).Text & "',1,0 )")
              DB.Execute ("INSERT INTO IG_DOCCONTROL VALUES('" & divcode & "','" & YearNo & "','E','" & txtFields1(0).Text & "','" & txtFields1(1).Text & "',1,0,0,0,0,'0',0 )")
              DB.CommitTrans
              Screen.MousePointer = 0
              stbar.Panels(2).Text = "Record Saved Successfully"
              MsgBox " Record Saved Successfully", vbInformation, head
          Call QUERY_MODE
'          BUTTON(0).Enabled = True
          If BUTTON(0).Enabled Then BUTTON(0).SetFocus
          Exit Sub
 End If
      If Opt = "mod" Then
          txtFields1(0).Locked = True
           If Combo1.Text = "C-Cotton Yarn" Then
               adoPrimaryRS("Product_cat") = "C"
           ElseIf Combo1.Text = "N-NCSY Yarn" Then
               adoPrimaryRS("Product_cat") = "N"
           ElseIf Combo1.Text = "A-Any" Then
               adoPrimaryRS("Product_cat") = "A"
           Else
               adoPrimaryRS("Product_cat") = "S"
           End If
         adoPrimaryRS("user_id") = usrid
         adoPrimaryRS("entdate") = Format(Date, "yyyy-mm-dd")
         adoPrimaryRS.UpdateBatch adAffectAll
         DB.CommitTrans
         Screen.MousePointer = 0
         stbar.Panels(2).Text = "Record Modified Successfully"
         MsgBox "Record Modified Successfully", vbInformation, head
         Call QUERY_MODE
'         BUTTON(0).Enabled = True
         If BUTTON(0).Enabled Then BUTTON(0).SetFocus
        Exit Sub
      End If
      
      If Opt = "del" Then
            
            'MsgBox "Are you sure you want to delete", vbYesNo, head
            'Set rs = New Recordset
            'rs.Open "Select country_code from IG_Country where country_code='" & txtFields1(0).Text & "'", DB
            a% = MsgBox("Are you sure you want to delete?", vbYesNo, head)
            If a = 6 Then
                      
            On Error GoTo delerr
            DB.Execute ("delete from IG_Cexinvtype where Cex_invtype='" + txtFields1(0).Text + "'")
            DB.Execute ("delete from IG_DOCCONTROL where doc_type = 'E' AND doc_ref ='" + txtFields1(0).Text + "'")
            DB.CommitTrans
            Screen.MousePointer = 0
            stbar.Panels(2).Text = "Record Deleted Successfully"
            MsgBox "Record Deleted Successfully", vbInformation, head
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
            Call QUERY_MODE
'            BUTTON(0).Enabled = True
            If BUTTON(0).Enabled Then BUTTON(0).SetFocus
            
            Exit Sub
      End If
          Opt = "qry"

delerr:
    If CStr(Mid$(err.Description, InStr(err.Description, "ORA") + 4, 5)) = "02292" Then
        MsgBox "This Invoice Type Cannot be deleted as dependencies exist.", vbInformation, head
        Opt = "del"
        BUTTON_Click (10)
    End If
        
            'If err.Number = "-214756" Then
            'MsgBox " '" & txtFields1(0).Text & "' cannot be Deleted as it is referred in another Table ", vbInformation, head
            'DB.RollbackTrans
            'Screen.MousePointer = 0
        Call QUERY_MODE
        Call NEWFORM(BUTTON, GSNO)
    Exit Sub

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
        
              Screen.MousePointer = 0
        
             Opt = " "
        Call QUERY_MODE
        Call NEWFORM(BUTTON, GSNO)
        If BUTTON(0).Enabled Then BUTTON(0).SetFocus
        
        
 Case 11
        
        Unload Me

 End Select

   On Error GoTo 0
   Exit Sub

BUTTON_Click_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure BUTTON_Click of Form CexInvType", vbInformation, head

  End Sub

Private Sub Combo1_GotFocus()

On Error GoTo Combo1_GotFocus_Error

        stbar.Panels(2).Text = "Please Select from the DropDown List"

Exit Sub
Combo1_GotFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Combo1_GotFocus of Form CexInvType", vbInformation, head
        
End Sub
Private Sub Combo1_Validate(Cancel As Boolean)
On Error Resume Next
If Combo1.Text = "" Or IsNull(Combo1.Text) Then
    MsgBox "Product Category cannot be empty", vbInformation, head
    Cancel = True
    Screen.MousePointer = 0
Else
    BUTTON(9).SetFocus
    stbar.Panels(2).Text = "Choose either SAVE or CANCEL Button"
End If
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
    'BUTTON(12).ToolTipText = "Print (Ctrl P)"
   ' BUTTON(13).ToolTipText = "Crystal (Ctrl Y)"
    
    Set DB = New Connection
    DB.CursorLocation = adUseClient
    DB.Open connectstring

    DATLAB.Caption = pdate
    stbar.Panels(1).Text = head
    
    Opt = "qry"
    Call QUERY_MODE

Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form CexInvType", vbInformation, head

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
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_KeyDown of Form CexInvType", vbInformation, head
End Sub

Public Sub QUERY_MODE()
On Error GoTo query_mode_Error

Opt = " "
       
        Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "select divcode,CEX_INVTYPE,description,PRODUCT_CAT FROM IG_Cexinvtype where divcode='" & divcode & "'", DB, adOpenStatic, adLockOptimistic
        If adoPrimaryRS.RecordCount = 0 Then
            MsgBox "No Records Found", vbInformation, head
        End If
                 
        Call bindcontls
             desc.Caption = "Query"
             'stbar.Panels(2).Text = "Query"
        If adoPrimaryRS.RecordCount > 0 Then
        Call NEWFORM(BUTTON, GSNO)
        Else
''        Call norecfound(BUTTON, 67)
        End If
        Call disablcontls
    
    Exit Sub

Exit Sub
query_mode_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure query_mode of Form CexInvType", vbInformation, head
End Sub
    
Public Sub bindcontls()
   On Error Resume Next
   
        For Each c In Me.Controls
        
            If TypeOf c Is TextBox Then
                Set c.DataSource = adoPrimaryRS
            End If
        
        Next
    
End Sub

Public Sub disablcontls()
        
On Error GoTo disablcontls_Error

        For Each c In Me.Controls
        
            If TypeOf c Is TextBox Then
                c.Locked = True
            End If
            
        Next
        
            Frame1(0).Enabled = False

Exit Sub
disablcontls_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure disablcontls of Form CexInvType", vbInformation, head
     
End Sub
Public Sub ENABLCONTLS()

On Error GoTo ENABLCONTLS_Error

      Frame1(0).Enabled = True
    
    For Each c In Me.Controls
    
        If TypeOf c Is TextBox Then
           c.Locked = False
        End If
    
    Next

Exit Sub
ENABLCONTLS_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ENABLCONTLS of Form CexInvType", vbInformation, head
     
End Sub

Private Sub Form_Resize()
On Error Resume Next
stbar.Panels(2).Width = Me.Width - (stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)
End Sub

Private Sub lovcancel_Click()
On Error GoTo lovcancel_Click_Error

        stbar.Panels(2).Text = ""
        Buttonframe.Enabled = True
        Frame3.Visible = False
        SSTab1.Visible = True
        Frame1(0).Enabled = True
       ' Command1.Visible = True
        DB.RollbackTrans
        Call QUERY_MODE
        If BUTTON(0).Enabled Then BUTTON(0).SetFocus

Exit Sub
lovcancel_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovcancel_Click of Form CexInvType", vbInformation, head
End Sub

Private Sub lovok_Click()
On Error GoTo lovok_Click_Error

        Buttonframe.Enabled = True
        Frame3.Visible = False
        SSTab1.Visible = True
        'Command1.Visible = True
        Buttonframe.Enabled = True
        Frame3.Visible = False
        SSTab1.Visible = True
        'Command1.Visible = True
    
    If Opt = "mod" Then
                
            Set adoPrimaryRS = New Recordset
            
            adoPrimaryRS.Open "Select CEX_INVTYPE,description,PRODUCT_CAT,user_id,entdate from IG_cexinvtype where  divcode = '" & divcode & "' and Cex_invtype= '" & Ksldesc1.Code & "'", DB, adOpenStatic, adLockOptimistic
            Call bindcontls
                 txtFields1(0).Locked = True
                 txtFields1(1).SetFocus
                 Frame1(0).Enabled = True
            
    ElseIf Opt = "del" Then
            
            Set adoPrimaryRS = New Recordset
            adoPrimaryRS.Open "Select CEX_INVTYPE,description,PRODUCT_CAT from IG_cexinvtype where  divcode = '" & divcode & "' and Cex_invtype= '" & Ksldesc1.Code & "'", DB, adOpenStatic, adLockOptimistic
                'adoprimaryrs.Open "Select COUNTRY_CODE,NAME,QUOTATYPE,ECGC_RATE,ECGC_CLASS FROM IG_COUNTRY where  COUNTRY_CODE= '" & Ksldesc1.code & "'", DB, adOpenStatic, adLockOptimistic
            Call bindcontls
            Call adddelmod(BUTTON)
                stbar.Panels(2).Text = "Choose either SAVE or CANCEL Button "
                BUTTON(9).SetFocus
           ' Call disablcontls
           
    End If

Exit Sub
lovok_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovok_Click of Form CexInvType", vbInformation, head

End Sub

Private Sub txtFields1_GotFocus(Index As Integer)
On Error GoTo txtFields1_GotFocus_Error

    Select Case Index
       
       Case 0
                stbar.Panels(2).Text = "Enter a maximum of 2 Characters"
           If Opt = "mod" Then
                stbar.Panels(2).Text = " Invoice Type Code cannot be Modified"
                
           End If
       
       Case 1
                stbar.Panels(2).Text = "Enter a maximum of 25 Characters"

     End Select

Exit Sub
txtFields1_GotFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields1_GotFocus of Form CexInvType", vbInformation, head
End Sub
Private Sub txtFields1_KeyPress(Index As Integer, KeyAscii As Integer)
    
On Error GoTo txtFields1_KeyPress_Error

    Select Case Index
       
       Case 0
             Call ToAlphaNumber(txtFields1(Index), 2, KeyAscii)
       
       Case 1
             Call ToAlphaNumber(txtFields1(Index), 25, KeyAscii)
       
End Select

Exit Sub
txtFields1_KeyPress_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields1_KeyPress of Form CexInvType", vbInformation, head

End Sub
Private Sub txtFields1_LostFocus(Index As Integer)
On Error GoTo txtFields1_LostFocus_Error

    Select Case Index
       
       Case 0
           stbar.Panels(2).Text = "  "
           
       'Case 4
           'Option1(0).SetFocus
           
   End Select

Exit Sub
txtFields1_LostFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields1_LostFocus of Form CexInvType", vbInformation, head
   
End Sub

Private Sub txtFields1_Validate(Index As Integer, Cancel As Boolean)

On Error GoTo txtFields1_Validate_Error

    If Opt = "add" Or Opt = "mod" Then
        
        If Not Trim(txtFields1(Index).Text) = "" Then
            txtFields1(Index).Text = UCase(txtFields1(Index).Text)
        End If
   
   Select Case Index
        Case 0
                   
            If Trim(txtFields1(0).Text) = "" Then
               MsgBox "Please Enter Invoice Type", vbInformation, head
               txtFields1(0).SetFocus
               Cancel = True
            End If
            
            If Opt = "mod" Then
                txtFields1(0).Locked = True
                'txtFields1(1).Locked = True
            End If
            
                        
            If Opt = "add" Then
                
                If Index = 0 Then
                    Dim RS2 As Recordset
                    Set RS2 = New Recordset
                        RS2.Open "select * from IG_Cexinvtype where CEX_INVTYPE='" & txtFields1(0) & "'", DB, adOpenDynamic, adLockBatchOptimistic
                            If RS2.RecordCount > 0 Then
                                MsgBox (" This Code already defined"), vbInformation, head
                                Cancel = True
                                txtFields1(0).Text = ""
                                
                              Exit Sub
                            End If
                End If
            
            End If
          
                 
        Case 1
        
            If txtFields1(1).Text = "" Then
               MsgBox "Please Enter Description", vbInformation, head
               Cancel = True
            End If
        
'        Case 2
'            If txtfields1(2).Text = "" Then
'               MsgBox "ECGC Rate cannot be empty", vbInformation, head
'               Cancel = True
'            End If
'
'
'         Case 3
'
'            If txtfields1(3).Text = "" Then
'                MsgBox "ECGC Class cannot be empty", vbInformation, head
'                Cancel = True
'            End If
'
       
    End Select
   End If

Exit Sub
txtFields1_Validate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields1_Validate of Form CexInvType", vbInformation, head
   
End Sub

Public Sub ToCash1(Obj As Object, maxlen As Integer, KeyAscii As Integer, Optional ary As Integer)
    
On Error GoTo ToCash1_Error

    If KeyAscii = 46 Or KeyAscii = 9 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 13 Then
    Else
       KeyAscii = 0
    End If
    
    If Not (InStr(Obj.Text, ".") = 0) And KeyAscii = 46 Then
           KeyAscii = 0
    End If
    
    If Not (InStr(Obj, ".") = 0) And Len(Obj) - InStr(Obj, ".") = ary And Not (KeyAscii = 8) And Not (KeyAscii = 9) Then
           KeyAscii = 0
    End If
    
    If Len(Obj) = maxlen And KeyAscii <> 46 And (InStr(Obj, ".") = 0) And Not (KeyAscii = 13) And KeyAscii <> 8 And KeyAscii <> 9 Then
       KeyAscii = 0
    End If

Exit Sub
ToCash1_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ToCash1 of Form CexInvType", vbInformation, head
End Sub

Public Sub CEXHeader(pg As Integer, c As Integer)
          
On Error GoTo CEXHeader_Error

          pg = 1
          Print #a,
          Print #a, Space(5) & Chr(27) & "E" & CENTRE(divname, 75, " ") & Chr(27) & "F"
          Print #a,
          Str = CStr(pdate) + Space(2)
          Print #a, Space(5) + "CEX INVOICE TYPE LISTING" + Space(28) + "Dt: " & Str + "Pg.:" & Padl(CStr(pg), 3, " ")
          Print #a, Space(5) + String(75, "-")
          Print #a, Space(5) + "CEXINVOICETYPE DESCRIPTION               PRODUCT CATEGORY"
          Print #a, Space(5) + String(75, "-")

Exit Sub
CEXHeader_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure CEXHeader of Form CexInvType", vbInformation, head
End Sub

Sub MODLOOKUP()



   On Error GoTo MODLOOKUP_Error

    LookUp.clear = True
    LookUp.query = "SELECT CEX_InvType""TYPE"",Description  FROM IG_Cexinvtype WHERE DIVCODE='" & divcode & "'"
    LookUp.DefCol = "Description"
    LookUp.ALIGN = "1500,4000"
    LookUp.Caption = "Central Excise Invoice Type Listing"
    
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
        Buttonframe.Enabled = True
        Frame3.Visible = False
        SSTab1.Visible = True
        'Command1.Visible = True
        Buttonframe.Enabled = True
        Frame3.Visible = False
        SSTab1.Visible = True
        'Command1.Visible = True
        If Opt = "mod" Then
                Set adoPrimaryRS = New Recordset
                adoPrimaryRS.Open "Select CEX_INVTYPE,description,PRODUCT_CAT,user_id,entdate from IG_cexinvtype where  divcode = '" & divcode & "' and Cex_invtype= '" & LookUp.Fields(0) & "'", DB, adOpenStatic, adLockOptimistic
                Call bindcontls
                Frame1(0).Enabled = True
                txtFields1(0).Locked = True
                txtFields1(1).SetFocus
                
        ElseIf Opt = "del" Then
                Set adoPrimaryRS = New Recordset
                adoPrimaryRS.Open "Select CEX_INVTYPE,description,PRODUCT_CAT from IG_cexinvtype where  divcode = '" & divcode & "' and Cex_invtype= '" & LookUp.Fields(0) & "'", DB, adOpenStatic, adLockOptimistic
                    'adoprimaryrs.Open "Select COUNTRY_CODE,NAME,QUOTATYPE,ECGC_RATE,ECGC_CLASS FROM IG_COUNTRY where  COUNTRY_CODE= '" & Ksldesc1.code & "'", DB, adOpenStatic, adLockOptimistic
                Call bindcontls
                Call adddelmod(BUTTON)
                stbar.Panels(2).Text = "Choose either SAVE or CANCEL Button "
                BUTTON(9).SetFocus
        End If
    Else
            Call BUTTON_Click(10)
    End If

   On Error GoTo 0
   Exit Sub

MODLOOKUP_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure MODLOOKUP of Form CexInvType", vbInformation, head

End Sub
