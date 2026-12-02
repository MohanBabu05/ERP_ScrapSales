VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{93E07915-5FBB-11D5-87AB-00C0A8562C82}#1.0#0"; "KSLDESC.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form Deladd 
   Caption         =   "Delivery Address"
   ClientHeight    =   5640
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10170
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   5640
   ScaleWidth      =   10170
   WindowState     =   2  'Maximized
   Begin VB.CommandButton BUTTON 
      Appearance      =   0  'Flat
      Height          =   550
      Index           =   12
      Left            =   4800
      Picture         =   "Deladd.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   51
      ToolTipText     =   "Yarn Confirmation Slip"
      Top             =   30
      Width           =   615
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   8400
      Top             =   840
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5595
      Left            =   1440
      TabIndex        =   31
      Top             =   1440
      Width           =   7785
      _ExtentX        =   13732
      _ExtentY        =   9869
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   " "
      TabPicture(0)   =   "Deladd.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame Frame1 
         Height          =   5340
         Left            =   120
         TabIndex        =   32
         Top             =   60
         Width           =   7485
         Begin VB.TextBox txtfields 
            DataField       =   "PAN"
            Height          =   360
            Index           =   15
            Left            =   1560
            MaxLength       =   10
            TabIndex        =   22
            Top             =   3280
            Width           =   3675
         End
         Begin VB.TextBox txtfields 
            DataField       =   "gstinno"
            Height          =   360
            Index           =   14
            Left            =   3390
            MaxLength       =   15
            TabIndex        =   23
            Top             =   3810
            Width           =   1845
         End
         Begin VB.TextBox txtfields 
            Enabled         =   0   'False
            Height          =   360
            Index           =   13
            Left            =   1560
            ScrollBars      =   1  'Horizontal
            TabIndex        =   21
            Top             =   2850
            Width           =   3675
         End
         Begin VB.TextBox txtfields 
            DataField       =   "gststatecode"
            Enabled         =   0   'False
            Height          =   360
            Index           =   12
            Left            =   1560
            TabIndex        =   48
            Top             =   3810
            Width           =   765
         End
         Begin VB.TextBox txtfields 
            DataField       =   "Phone"
            Height          =   360
            Index           =   11
            Left            =   1560
            MaxLength       =   15
            TabIndex        =   24
            Top             =   4245
            Width           =   2145
         End
         Begin VB.TextBox txtfields 
            DataField       =   "CSTNO"
            Height          =   360
            Index           =   10
            Left            =   4485
            MaxLength       =   15
            TabIndex        =   26
            Top             =   4620
            Width           =   2280
         End
         Begin VB.TextBox txtfields 
            DataField       =   "TINNO"
            Height          =   360
            Index           =   9
            Left            =   1560
            MaxLength       =   15
            TabIndex        =   25
            Top             =   4665
            Width           =   2115
         End
         Begin VB.TextBox txtfields 
            DataField       =   "delcode"
            Height          =   360
            Index           =   8
            Left            =   1560
            MaxLength       =   10
            TabIndex        =   43
            Top             =   742
            Width           =   990
         End
         Begin VB.TextBox txtfields 
            DataField       =   "SLCODE"
            Height          =   360
            Index           =   0
            Left            =   1560
            MaxLength       =   10
            TabIndex        =   12
            Top             =   337
            Width           =   990
         End
         Begin VB.TextBox txtfields 
            DataField       =   "CNAME"
            Height          =   360
            Index           =   2
            Left            =   2580
            MaxLength       =   50
            TabIndex        =   13
            Top             =   742
            Width           =   4815
         End
         Begin VB.TextBox txtfields 
            DataField       =   "SLNAME"
            Height          =   360
            Index           =   1
            Left            =   2580
            MaxLength       =   50
            TabIndex        =   42
            Top             =   330
            Width           =   4815
         End
         Begin VB.TextBox txtfields 
            DataField       =   "ADD3"
            Height          =   360
            Index           =   5
            Left            =   1560
            MaxLength       =   40
            TabIndex        =   17
            Top             =   1995
            Width           =   5835
         End
         Begin VB.TextBox txtfields 
            DataField       =   "ADD2"
            Height          =   360
            Index           =   4
            Left            =   1560
            MaxLength       =   40
            TabIndex        =   16
            Top             =   1575
            Width           =   5835
         End
         Begin VB.TextBox txtfields 
            DataField       =   "CITY"
            Height          =   360
            Index           =   6
            Left            =   1560
            MaxLength       =   30
            TabIndex        =   19
            Top             =   2422
            Width           =   2955
         End
         Begin VB.TextBox txtfields 
            DataField       =   "PIN"
            Height          =   360
            Index           =   7
            Left            =   5550
            MaxLength       =   7
            TabIndex        =   20
            Top             =   2422
            Width           =   1845
         End
         Begin VB.TextBox txtfields 
            DataField       =   "ADD1"
            Height          =   360
            Index           =   3
            Left            =   1560
            MaxLength       =   40
            TabIndex        =   15
            Top             =   1177
            Width           =   5835
         End
         Begin VB.Label Label5 
            Caption         =   "PAN"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   255
            TabIndex        =   52
            Top             =   3390
            Width           =   1095
         End
         Begin VB.Label Label4 
            Caption         =   "State"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   255
            TabIndex        =   50
            Top             =   2950
            Width           =   1095
         End
         Begin VB.Label Label3 
            Caption         =   "GST Number"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   2400
            TabIndex        =   49
            Top             =   3900
            Width           =   1080
         End
         Begin VB.Label Label2 
            Caption         =   "GST StateCode"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   255
            TabIndex        =   47
            Top             =   3900
            Width           =   1245
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Phone No. "
            Height          =   195
            Index           =   7
            Left            =   255
            TabIndex        =   46
            Top             =   4335
            Width           =   810
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "C.S.T No."
            Height          =   195
            Index           =   5
            Left            =   3750
            TabIndex        =   45
            Top             =   4695
            Width           =   705
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "TIN No."
            Height          =   195
            Index           =   4
            Left            =   255
            TabIndex        =   44
            Top             =   4725
            Width           =   570
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Delivery Id"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   255
            TabIndex        =   14
            Top             =   405
            Width           =   750
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Place"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   255
            TabIndex        =   41
            Top             =   2490
            Width           =   405
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Company Name"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   3
            Left            =   255
            TabIndex        =   40
            Top             =   810
            Width           =   1125
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Pin Code"
            Height          =   195
            Index           =   6
            Left            =   4560
            TabIndex        =   39
            Top             =   2490
            Width           =   645
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Address"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   255
            TabIndex        =   33
            Top             =   1200
            Width           =   570
         End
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
      ScaleWidth      =   10170
      TabIndex        =   29
      Top             =   5040
      Width           =   10170
   End
   Begin VB.Frame Buttonframe 
      Height          =   705
      Left            =   0
      TabIndex        =   18
      Top             =   -90
      Width           =   11850
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Deladd.frx":045E
         Height          =   550
         Index           =   8
         Left            =   3240
         Picture         =   "Deladd.frx":08A8
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Last Record (Ctrl E)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Cancel          =   -1  'True
         CausesValidation=   0   'False
         DownPicture     =   "Deladd.frx":0C0A
         Height          =   550
         Index           =   10
         Left            =   4290
         Picture         =   "Deladd.frx":0F14
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Cancel (Ctrl Z) "
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Deladd.frx":1290
         Height          =   550
         Index           =   9
         Left            =   3765
         Picture         =   "Deladd.frx":159A
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Save (Ctrl S)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Deladd.frx":193C
         Height          =   550
         Index           =   11
         Left            =   5415
         Picture         =   "Deladd.frx":1D86
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Exit (Ctrl Q)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Deladd.frx":211B
         Height          =   550
         Index           =   7
         Left            =   2715
         Picture         =   "Deladd.frx":2565
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Previous Record (Ctrl O)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   550
         Index           =   3
         Left            =   11460
         Picture         =   "Deladd.frx":28B5
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "List (Ctrl L)"
         Top             =   120
         Visible         =   0   'False
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Deladd.frx":2C4C
         Height          =   550
         Index           =   1
         Left            =   570
         Picture         =   "Deladd.frx":2F56
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Modify (Ctrl M)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Deladd.frx":32D0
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
         Picture         =   "Deladd.frx":35DA
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Delete (Ctrl -)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Deladd.frx":3976
         Height          =   550
         Index           =   5
         Left            =   1665
         Picture         =   "Deladd.frx":3DC0
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "First Record (Ctrl F)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Deladd.frx":4125
         Height          =   550
         Index           =   0
         Left            =   45
         Picture         =   "Deladd.frx":442F
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Add (Ctrl +)"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Deladd.frx":47C2
         Height          =   550
         Index           =   6
         Left            =   2190
         Picture         =   "Deladd.frx":4C0C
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
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   7050
         TabIndex        =   28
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
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   10380
         TabIndex        =   27
         Top             =   300
         Width           =   630
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   30
      Top             =   5340
      Width           =   10170
      _ExtentX        =   17939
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
   Begin VB.Frame Frame3 
      Height          =   4710
      Left            =   1440
      TabIndex        =   34
      Top             =   1440
      Visible         =   0   'False
      Width           =   7770
      Begin VB.CommandButton lovcancel 
         Caption         =   "&Cancel"
         DownPicture     =   "Deladd.frx":4F59
         Height          =   660
         Left            =   4050
         Picture         =   "Deladd.frx":533B
         Style           =   1  'Graphical
         TabIndex        =   36
         Top             =   3975
         Width           =   1185
      End
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "Deladd.frx":570E
         Height          =   660
         Left            =   2355
         Picture         =   "Deladd.frx":5AF4
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   3975
         Width           =   1185
      End
      Begin KSLDESCOCX.Ksldesc Ksldesc1 
         Height          =   3285
         Left            =   375
         TabIndex        =   37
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
         TabIndex        =   38
         Top             =   120
         Width           =   7725
      End
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Delivery Address"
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
      Left            =   1530
      TabIndex        =   4
      Top             =   885
      Width           =   2145
   End
End
Attribute VB_Name = "Deladd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim DB As Connection
Dim Opt As String
Dim Str As String
Dim PC As String
Dim Rs, rs1 As New Recordset
Public type1 As String
Dim rsCommand1 As Recordset
Dim pg1 As Integer
Dim a As Integer
Dim co As Integer
Dim da As String
Dim rsstate As New Recordset
Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error GoTo adoPrimaryRS_MoveComplete_Error

If Opt = "qry" And Not adoPrimaryRS.EOF And Not adoPrimaryRS.BOF Then
    stbar.Panels(2).Text = "Record " & CStr(adoPrimaryRS.AbsolutePosition) & "  of  " & CStr(adoPrimaryRS.RecordCount)
End If

Exit Sub
adoPrimaryRS_MoveComplete_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure adoPrimaryRS_MoveComplete of Form Deladd", vbInformation, head
End Sub
Private Sub BUTTON_Click(Index As Integer)
intervalMinutes = -1

On Error GoTo BUTTON_Click_Error

Select Case Index
Case 0
    Opt = "add"
    desc.Caption = "Addition"
    
    Set adoPrimaryRS = New Recordset
    adoPrimaryRS.Open "select SLCODE,SLNAME,CNAME,ADD1,ADD2,ADD3,CITY,PIN,delcode,TINNo,CSTNo,Phone,gstinno,gststatecode,PAN from ig_DELADD where 1=2", DB, adOpenStatic, adLockOptimistic
    Call ENABLCONTLS
    Call bindcontls
    txtfields(7).Text = ""
    adoPrimaryRS.AddNew
    Call adddelmod(BUTTON)
    txtfields(0).SetFocus
    txtfields(13).Text = ""
    desc.Caption = "Addition"
    Screen.MousePointer = 11
'    SSTab1.Visible = False
'    Frame3.Visible = True
'    Frame3.ZOrder
'    Buttonframe.Enabled = False
'    listlb.Caption = "Supplier Code Selection"
'    Ksldesc1.Conn = connectstring
'    Ksldesc1.Table = "fa_slmas where substring(slcode,1,1) = 'D'"
'    Ksldesc1.listfield1 = "slcode"
'    Ksldesc1.listfield2 = "slname"
'    Ksldesc1.SetFocus
'
'    stbar.Panels(2).Text = "Select Code from the List"
'    Screen.MousePointer = 0
            
Case 1
   ' Modification
    If Record_Exists("ig_DELADD") = False Then Exit Sub
    Opt = "mod"
    desc.Caption = "Modification"
    Screen.MousePointer = 11
'    SSTab1.Visible = False
    DB.BeginTrans
        
    LookUp.clear = True
    LookUp.query = "SELECT DISTINCT slcode as Code, Slname as Description from Ig_Deladd"
    LookUp.ALIGN = "1500,3500"
    LookUp.DefCol = "Description"
    LookUp.Caption = "Customer Listing"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
       txtfields(0).Text = LookUp.Fields(0)
       txtfields(1).Text = LookUp.Fields(1)
     '  txtFields(8).Text = LookUp.Fields(2)
       LookUp.clear = True
        LookUp.query = "SELECT isnull(Delcode,'') as Code,CName as Description,City,gstinno,gststatecode from Ig_Deladd Where slcode='" & txtfields(0).Text & "'"
        LookUp.ALIGN = "1500,3500"
        LookUp.DefCol = "Description"
        LookUp.Caption = "Customer Listing"
        LookUp.Show vbModal
        If LookUp.Cancel = False Then
                If LookUp.Fields(0) = "" Then
                    MsgBox "delivery code is empty", vbInformation, head
                    Exit Sub
                End If
                txtfields(2).Text = ""
                txtfields(3).Text = ""
                txtfields(4).Text = ""
                txtfields(5).Text = ""
                txtfields(6).Text = ""
                txtfields(7).Text = ""
                txtfields(9).Text = ""
                txtfields(10).Text = ""
                txtfields(15).Text = ""
                txtfields(8).Text = LookUp.Fields(0)
                
                Set rsstate = New Recordset
                rsstate.Open "select name as statename from ig_state where gststatecode='" & IIf(IsNull(LookUp.Fields(4)), 0, LookUp.Fields(4)) & "'", DB, adOpenStatic, adLockOptimistic
                
                If rsstate.RecordCount > 0 Then
                    txtfields(12).Text = LookUp.Fields(4)
                    txtfields(13).Text = rsstate("statename")
                    txtfields(14).Text = LookUp.Fields(3)
                End If
                Set SLC = New Recordset
                SLC.Open "SELECT ADD1,ADD2,ADD3,CITY,PIN,delcode,TINNO,CSTNO,PAN FROM IG_DELADD WHERE SLCODE='" & Trim(txtfields(0).Text) & "' AND delcode='" & LookUp.Fields(0) & "'", DB, adOpenStatic

                Set adoPrimaryRS = New Recordset
'                adoPrimaryRS.Open "SELECT isnull(slcode,'') as slcode,isnull(Slname,'') as Slname," & _
'                                  " isnull(ADD1,'') as ADD1,isnull(CName,'') as CName,isnull(ADD2,'') as ADD2," & _
'                                  " isnull(ADD3,'') as ADD3,isnull(CITY,'') as CITY,isnull(PIN,'') as PIN," & _
'                                  " isnull(delcode,'') as delcode,isnull(TINNO,'') as TINNO,isnull(CSTNO,'') as CSTNO,isnull(Phone,'') as Phone FROM IG_DELADD WHERE SLCODE='" & Trim(TXTFIELDS(0).Text) & "' AND delcode='" & TXTFIELDS(8).Text & "'", db, adOpenStatic, adLockBatchOptimistic
                                  
                adoPrimaryRS.Open "SELECT slcode,Slname, ADD1,CName ,ADD2, ADD3,CITY,PIN, delcode,TINNO,CSTNO,Phone,gstinno,gststatecode,PAN FROM IG_DELADD WHERE SLCODE='" & Trim(txtfields(0).Text) & "' AND delcode='" & txtfields(8).Text & "'", DB, adOpenStatic, adLockBatchOptimistic
                                  
                If IsNull(adoPrimaryRS("CName")) Then
                    txtfields(2).Text = ""
                Else
                    txtfields(2).Text = adoPrimaryRS("CName")
                End If
                If IsNull(adoPrimaryRS("ADD1")) Then
                    txtfields(3).Text = ""
                Else
                     txtfields(3).Text = adoPrimaryRS("ADD1")
                End If
                If IsNull(adoPrimaryRS("ADD2")) Then
                    txtfields(4).Text = ""
                Else
                    txtfields(4).Text = adoPrimaryRS("ADD2")
                End If
                If IsNull(adoPrimaryRS("ADD3")) Then
                    txtfields(5).Text = ""
                Else
                    txtfields(5).Text = adoPrimaryRS("ADD3")
                End If
                If IsNull(adoPrimaryRS("CITY")) Then
                    txtfields(6).Text = ""
                Else
                    txtfields(6).Text = adoPrimaryRS("CITY")
                End If
                If IsNull(adoPrimaryRS("PIN")) Then
                    txtfields(7).Text = ""
                Else
                    txtfields(7).Text = adoPrimaryRS("PIN")
                End If
                If IsNull(adoPrimaryRS("delcode")) Then
                    txtfields(8).Text = ""
                Else
                    txtfields(8).Text = adoPrimaryRS("delcode")
                End If
                If IsNull(adoPrimaryRS("TINNO")) Then
                    txtfields(9).Text = ""
                Else
                    txtfields(9).Text = adoPrimaryRS("TINNO")
                End If
                If IsNull(txtfields(9).Text = adoPrimaryRS("CSTNO")) Then
                    txtfields(10).Text = ""
                Else
                    txtfields(10).Text = adoPrimaryRS("CSTNO")
                End If
                If IsNull(adoPrimaryRS("Phone")) Then
                    txtfields(11).Text = ""
                Else
                    txtfields(11).Text = adoPrimaryRS("Phone")
                End If
                
                If IsNull(adoPrimaryRS("PAN")) Then
                    txtfields(15).Text = ""
                Else
                    txtfields(15).Text = adoPrimaryRS("PAN")
                End If
 

        Else
            BUTTON_Click (10)
        End If
        
    Else
        BUTTON_Click (10)
    End If
    
    stbar.Panels(2).Text = "Select Code from the List"
    Call adddelmod(BUTTON)
    Call ENABLCONTLS
    Screen.MousePointer = 0


Case 2
    'Deletion
    If Record_Exists("ig_DELADD") = False Then Exit Sub
    Opt = "del"
    
    desc.Caption = "Deletion"
    Screen.MousePointer = 11
'    SSTab1.Visible = False
    DB.BeginTrans
        
    LookUp.clear = True
    LookUp.query = "SELECT DISTINCT slcode as Code, Slname as Description from Ig_Deladd"
    LookUp.ALIGN = "1500,3500"
    LookUp.DefCol = "Description"
    LookUp.Caption = "Customer Listing"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
       txtfields(0).Text = LookUp.Fields(0)
       txtfields(1).Text = LookUp.Fields(1)
'       txtFields(8).Text = LookUp.Fields(2)
        LookUp.clear = True
        LookUp.query = "SELECT isnull(Delcode,'') as Code,CName as Description,City,gstinno,gststatecode from Ig_Deladd Where slcode='" & Trim(txtfields(0).Text) & "'"
        LookUp.ALIGN = "1500,3500"
        LookUp.DefCol = "Description"
        LookUp.Caption = "Customer Listing"
        LookUp.Show vbModal
        If LookUp.Cancel = False Then
            If LookUp.Fields(0) = "" Then
                MsgBox "Delikvery code is empty", vbInformation, head
                Exit Sub
            End If
                txtfields(8).Text = LookUp.Fields(0)
                LookUp.clear = True
                txtfields(2).Text = ""
                txtfields(3).Text = ""
                txtfields(4).Text = ""
                txtfields(5).Text = ""
                txtfields(6).Text = ""
                txtfields(7).Text = ""
                txtfields(9).Text = ""
                txtfields(10).Text = ""


                Set rsstate = New Recordset
                rsstate.Open "select name as statename from ig_state where gststatecode='" & LookUp.Fields(4) & "'", DB, adOpenStatic, adLockOptimistic
                
                
                txtfields(12).Text = LookUp.Fields(4)
                If Not rsstate.EOF Then
                    txtfields(13).Text = rsstate("statename")
                End If
                txtfields(14).Text = LookUp.Fields(3)


'                Set SLC = New Recordset
'                SLC.Open "SELECT ADD1,ADD2,ADD3,CITY,PIN,delcode,TINNO,CSTNO FROM IG_DELADD WHERE SLCODE='" & Trim(TXTFIELDS(0).Text) & "' AND delcode='" & LookUp.Fields(0) & "'", db, adOpenStatic
                
                Set adoPrimaryRS = New Recordset
                adoPrimaryRS.Open "SELECT isnull(slcode,'') as slcode,isnull(Slname,'') as Slname," & _
                                  " isnull(ADD1,'') as ADD1,isnull(CName,'') as CName,isnull(ADD2,'') as ADD2," & _
                                  " isnull(ADD3,'') as ADD3,isnull(CITY,'') as CITY,isnull(PIN,'') as PIN," & _
                                  " isnull(delcode,'') as delcode,isnull(TINNO,'') as TINNO,isnull(CSTNO,'') as CSTNO,isnull(Phone,'')Phone,gstinno,gststatecode,isnull(PAN,'')PAN FROM IG_DELADD WHERE SLCODE='" & Trim(txtfields(0).Text) & "' AND delcode='" & txtfields(8).Text & "'", DB, adOpenStatic, adLockBatchOptimistic
                                  
                txtfields(2).Text = adoPrimaryRS("CName")
                txtfields(3).Text = adoPrimaryRS("ADD1")
                txtfields(4).Text = adoPrimaryRS("ADD2")
                txtfields(5).Text = adoPrimaryRS("ADD3")
                txtfields(6).Text = adoPrimaryRS("CITY")
                txtfields(7).Text = adoPrimaryRS("PIN")
                txtfields(8).Text = adoPrimaryRS("delcode")
                txtfields(9).Text = adoPrimaryRS("TINNO")
                txtfields(10).Text = adoPrimaryRS("CSTNO")
                txtfields(11).Text = adoPrimaryRS("Phone")
                txtfields(15).Text = adoPrimaryRS("pan")
                
        Else
            BUTTON_Click (10)
        End If
        
    Else
        BUTTON_Click (10)
    End If
    
    stbar.Panels(2).Text = "Select Code from the List"
    Call adddelmod(BUTTON)
    Call ENABLCONTLS
    Screen.MousePointer = 0
Case 3
    'Listing
    Set rep = New Report.ReportView
    a = FreeFile
    pg1 = 1
    co = 0
    'Open "c:\DELADD.txt" For Output As #a
     Open KALFOLDERDATA & "\DELADD.TXT" For Output As #a
    Call header(pg1, co)
    Set Rs = New Recordset
    Rs.Open "select  SLCODE,SLNAME from ig_DELADD ", DB, adOpenStatic, adLockOptimistic
    
    If Rs.BOF Then
        MsgBox "No records found ", vbInformation, head
        Close #a
        Exit Sub
    End If
   
    Rs.MoveFirst
    Do While Not Rs.EOF
        Print #a, Space(5) + Padr(CStr(Rs(0)), 10, " "); Space(2) + Padr(CStr(Rs(1)), 50, " ")
        c = c + 1
        Print #a,
        c = c + 1
        Set RSS = New Recordset
        RSS.Open "select cname,add1,add2,add3,city,pin from ig_deladd where slcode='" & Rs(0) & "' and slname='" & Rs(1) & "'", DB, adOpenStatic
        Do While Not RSS.EOF
            Print #a, Space(5) & Padr(RSS("cname"), 30, " ") & Space(1) & Padr(RSS("add1"), 30, " ") & Space(1) & Padr(RSS("add2"), 30, " ") & Space(1) & Padr(RSS("add3"), 30, " ") & Space(1) & Padr(RSS("city"), 28, " ") & Space(1) & Padr(RSS("pin"), 7, " ")
            c = c + 1
            RSS.MoveNext
            If c > pagelen Then
            Print #a, Chr(12)
            pg1 = pg1 + 1
            c = 0
            Call header(pg1, co)
            End If
        Rs.MoveNext
        If c > pagelen Then
            Print #a, Chr(12)
            pg1 = pg1 + 1
            c = 0
            Call header(pg1, co)
        End If
        Loop
        Print #a,
        c = c + 1
    Loop
    Print #a, Space(5) + String(160, "-")
    Print #a, Chr(12)
    Close #a
'    Open "c:\DELADD.bat" For Output As #a
'    Print #a, "cd\"
'    Print #a, "c:"
'    Print #a, "cd\"
'    Print #a, "DELADD.txt > prn"
'    Close #a
'    REP.txtfile = "c:\DELADD.txt"
'    REP.Batfile = "c:\DELADD.bat"
     a = FreeFile
     Call KALBATPROCESS("DELADD")
    
Case 5
    'first
    Opt = "qry"
    desc.Caption = "Query"
    On Error GoTo GoFirstError
    adoPrimaryRS.MoveFirst
    'calling fir procedure from module
    If adoPrimaryRS.RecordCount = 0 Then
        BUTTON(5).Enabled = False
        BUTTON(6).Enabled = False
        BUTTON(7).Enabled = False
        BUTTON(8).Enabled = False
    Else
        Call FIR(BUTTON)
        
        Set rsstate = New Recordset
        rsstate.Open "select name as statename from ig_state where gststatecode='" & txtfields(12).Text & "'", DB, adOpenStatic, adLockOptimistic
        txtfields(13).Text = rsstate("statename")
    End If
    Exit Sub
GoFirstError:

Case 6
    'next
    Opt = "qry"
    desc.Caption = "Query"
    On Error GoTo GoNextError
    If Not adoPrimaryRS.EOF Then
        adoPrimaryRS.MoveNext
        BUTTON(5).Enabled = True
        BUTTON(7).Enabled = True
        BUTTON(6).Enabled = True
        BUTTON(8).Enabled = True
        
        If txtfields(12).Text <> "" Then
            Set rsstate = New Recordset
            rsstate.Open "select name as statename from ig_state where gststatecode='" & txtfields(12).Text & "'", DB, adOpenStatic, adLockOptimistic
            txtfields(13).Text = rsstate("statename")
        Else
            txtfields(13).Text = ""
        End If
    End If
    If adoPrimaryRS.EOF And adoPrimaryRS.RecordCount > 0 Then
        Beep
        BUTTON(6).Enabled = False
        BUTTON(8).Enabled = False
        BUTTON(5).Enabled = True
        BUTTON(7).Enabled = True
        adoPrimaryRS.MoveLast
    End If
    Exit Sub
GoNextError:

Case 7
    'previous
    Opt = "qry"
    desc.Caption = "Query"
    On Error GoTo GoPrevError
    If Not adoPrimaryRS.BOF Then
        adoPrimaryRS.MovePrevious
        BUTTON(5).Enabled = True
        BUTTON(7).Enabled = True
        BUTTON(6).Enabled = True
        BUTTON(8).Enabled = True
        If txtfields(12).Text <> "" Then
            Set rsstate = New Recordset
            rsstate.Open "select name as statename from ig_state where gststatecode='" & txtfields(12).Text & "'", DB, adOpenStatic, adLockOptimistic
            txtfields(13).Text = rsstate("statename")
        Else
            txtfields(13).Text = ""
        End If
    End If
    If adoPrimaryRS.BOF And adoPrimaryRS.RecordCount > 0 Then
        Beep
        BUTTON(5).Enabled = False
        BUTTON(7).Enabled = False
        BUTTON(6).Enabled = True
        BUTTON(8).Enabled = True
        adoPrimaryRS.MoveFirst
    End If
    Exit Sub
GoPrevError:
       
Case 8
    'last
    Opt = "qry"
    desc.Caption = "Query"
    On Error GoTo GoLastError
    adoPrimaryRS.MoveLast
    If txtfields(12).Text <> "" Then
        Set rsstate = New Recordset
        rsstate.Open "select name as statename from ig_state where gststatecode='" & txtfields(12).Text & "'", DB, adOpenStatic, adLockOptimistic
        txtfields(13).Text = rsstate("statename")
    Else
        txtfields(13).Text = ""
    End If
    
    Call las(BUTTON)
    Exit Sub
GoLastError:
           
   
Case 9
    'Save
    If Opt = "add" Or Opt = "mod" Then
    
        If Trim(txtfields(0).Text) = "" And FALink() Then
            MsgBox "Please Enter Code ", vbInformation, head
            txtfields(0).SetFocus
            Exit Sub
        End If
        If Trim(txtfields(1).Text) = "" And FALink() Then
            MsgBox "Please Enter Name ", vbInformation, head
            txtfields(1).SetFocus
            Exit Sub
        End If
        If Trim(txtfields(2).Text) = "" And FALink() Then
            MsgBox "Please Enter Company Name ", vbInformation, head
            txtfields(2).SetFocus
            Exit Sub
        End If
        
        If Trim(txtfields(12).Text) = "" Then
            MsgBox "Please Enter State code...!", vbInformation, head
            txtfields(12).SetFocus
            Exit Sub
        End If
        
        If Trim(txtfields(14).Text) = "" Then
            MsgBox "Please Enter GST Number...!", vbInformation, head
            txtfields(14).SetFocus
            Exit Sub
        End If
        
        
   End If
    On Error GoTo saveerror
    Screen.MousePointer = 11
    
'    If adoPrimaryRS.RecordCount > 0 Then adoPrimaryRS.MoveFirst
    If Opt = "add" Then
    DB.BeginTrans
'        Do While Not adoPrimaryRS.EOF
            adoPrimaryRS("SLCODE") = txtfields(0).Text
            adoPrimaryRS("SLNAME") = txtfields(1).Text
            adoPrimaryRS("CNAME") = txtfields(2).Text
            adoPrimaryRS("ADD1") = txtfields(3).Text
            adoPrimaryRS("ADD2") = txtfields(4).Text
            adoPrimaryRS("ADD3") = txtfields(5).Text
            adoPrimaryRS("CITY") = txtfields(6).Text
            adoPrimaryRS("PIN") = txtfields(7).Text
            adoPrimaryRS("TINNO") = txtfields(9).Text
            adoPrimaryRS("CSTNO") = txtfields(10).Text
            adoPrimaryRS("Phone") = txtfields(11).Text
                        
            adoPrimaryRS("gststatecode") = txtfields(12).Text
            adoPrimaryRS("gstinno") = txtfields(14).Text
            adoPrimaryRS("Pan") = txtfields(15).Text
'            adoPrimaryRS.MoveNext
'        Loop
        
        adoPrimaryRS.UpdateBatch adAffectAll
        DB.CommitTrans
        Screen.MousePointer = 0
        MsgBox " Record Saved Successfully", vbInformation, head
        stbar.Panels(2).Text = "Record Saved Successfully"
        txtfields(13).Text = ""
        Call QUERY_MODE
        BUTTON(0).Enabled = True
        BUTTON(0).SetFocus
        Exit Sub
    End If
    If Opt = "mod" Then
'        Do While Not adoPrimaryRS.EOF
            adoPrimaryRS("SLCODE") = txtfields(0).Text
            adoPrimaryRS("SLNAME") = txtfields(1).Text
            adoPrimaryRS("CNAME") = txtfields(2).Text
            adoPrimaryRS("ADD1") = txtfields(3).Text
            adoPrimaryRS("ADD2") = txtfields(4).Text
            adoPrimaryRS("ADD3") = txtfields(5).Text
            adoPrimaryRS("CITY") = txtfields(6).Text
            adoPrimaryRS("PIN") = txtfields(7).Text
            adoPrimaryRS("delcode") = txtfields(8).Text
            adoPrimaryRS("TINNO") = txtfields(9).Text
            adoPrimaryRS("CSTNO") = txtfields(10).Text
            adoPrimaryRS("Phone") = txtfields(11).Text
            
            adoPrimaryRS("gststatecode") = txtfields(12).Text
            adoPrimaryRS("gstinno") = txtfields(14).Text
            adoPrimaryRS("Pan") = txtfields(15).Text
'            adoPrimaryRS.MoveNext
'        Loop
        adoPrimaryRS.UpdateBatch adAffectAll
        DB.CommitTrans
        Screen.MousePointer = 0
        MsgBox "Record Modified Successfully", vbInformation, head
        stbar.Panels(2).Text = "Record Modified Successfully"
        Call QUERY_MODE
        BUTTON(0).Enabled = True
        BUTTON(0).SetFocus
        Exit Sub
    End If
    If Opt = "del" Then
        On Error GoTo delerror
        a = MsgBox("Do you want to delete this Record?", vbYesNo, head)
        If a = 6 Then
            DB.Execute ("delete from ig_deladd where slcode='" + txtfields(0).Text + "' and Delcode='" + txtfields(8).Text + "'")
            DB.CommitTrans
            Screen.MousePointer = 0
            MsgBox "Record Deleted Successfully", vbInformation, head
            stbar.Panels(2).Text = "Record Deleted Successfully"
            Call QUERY_MODE
            BUTTON(0).Enabled = True
            BUTTON(0).SetFocus
            Exit Sub
        Else
            Screen.MousePointer = 0
            MsgBox "Deletion cancelled", vbInformation, head
            DB.CommitTrans
            Opt = " "
            Call QUERY_MODE
            BUTTON(0).Enabled = True
            BUTTON(0).SetFocus
            Screen.MousePointer = 0
            Exit Sub
        End If
    End If
    
delerror:
    Screen.MousePointer = 0
    MsgBox "This Record Cannot be deleted as Dependencies exists", vbInformation, head
    DB.RollbackTrans
    Call QUERY_MODE
    BUTTON(0).SetFocus
    Exit Sub
                        
saveerror:
    If Opt = "add" Then
        MsgBox err.Number, vbInformation, head
        Screen.MousePointer = 0
        DB.RollbackTrans
        Call QUERY_MODE
        BUTTON(0).SetFocus
        Exit Sub
    ElseIf Opt = "mod" Then
        MsgBox "Error during Modification", vbInformation, head
        Screen.MousePointer = 0
        DB.RollbackTrans
        Call QUERY_MODE
        BUTTON(0).SetFocus
        Exit Sub
    End If
        
Case 10

    'CANCEL
    On Error Resume Next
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
'    Call cancl(BUTTON, 6)
    BUTTON(0).SetFocus
    
Case 11
Reset
    Unload Me
    Case 12
    Dim CystalrptDelAddr As New clsCrystal
    Set CystalrptDelAddr.cryRept = Cry_Set_DelAddr
    CystalrptDelAddr.CrystalPrint
    CrystalReport1.Reset
    CrystalReport1.Connect = connectstring
    CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
    CrystalReport1.ParameterFields(0) = "@divcode;" & Divcode & ""
    CrystalReport1.WindowShowPrintSetupBtn = True
    CrystalReport1.WindowShowSearchBtn = True
    CrystalReport1.WindowState = crptMaximized
    SendKeys "{ENTER}"
    CrystalReport1.Action = 1
    CrystalReport1.PrinterCopies = 1
    Screen.MousePointer = 0
End Select
intervalMinutes = -1

Exit Sub
BUTTON_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure BUTTON_Click of Form Deladd", vbInformation, head
End Sub

Private Sub Form_Load()
intervalMinutes = -1
On Error GoTo Form_Load_Error

    Set DB = New Connection
    DB.CursorLocation = adUseClient
    DB.Open connectstring
    DATLAB.Caption = pdate
    Opt = "qry"
    stbar.Panels(1).Text = head
    Call QUERY_MODE
intervalMinutes = -1
Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form Deladd", vbInformation, head
End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
intervalMinutes = -1
On Error GoTo Form_KeyDown_Error

     If KeyCode = 13 Then
        SendKeys ("{tab}")
    ElseIf KeyCode = vbKeyA And Shift = 2 Then
        If BUTTON(0).Enabled Then Call BUTTON_Click(0)
    ElseIf KeyCode = vbKeyM And Shift = 2 Then
        If BUTTON(1).Enabled Then Call BUTTON_Click(1)
    ElseIf KeyCode = vbKeyD And Shift = 2 Then
        If BUTTON(2).Enabled Then Call BUTTON_Click(2)
    ElseIf KeyCode = vbKeyL And Shift = 2 Then
        If BUTTON(3).Enabled Then Call BUTTON_Click(3)
    ElseIf KeyCode = vbKeyF And Shift = 2 Then
'        If BUTTON(4).Enabled Then Call BUTTON_Click(4)
    ElseIf KeyCode = vbKeyLeft And Shift = 2 Then
        If BUTTON(5).Enabled Then Call BUTTON_Click(5)
    ElseIf KeyCode = vbKeyDown And Shift = 2 Then
        If BUTTON(6).Enabled Then Call BUTTON_Click(6)
    ElseIf KeyCode = vbKeyUp And Shift = 2 Then
        If BUTTON(7).Enabled Then Call BUTTON_Click(7)
     ElseIf KeyCode = vbKeyRight And Shift = 2 Then
        If BUTTON(8).Enabled Then Call BUTTON_Click(8)
    ElseIf KeyCode = vbKeyS And Shift = 2 Then
        If BUTTON(9).Enabled Then Call BUTTON_Click(9)
    ElseIf KeyCode = vbKeyBack And Shift = 2 Then
        If BUTTON(10).Enabled Then Call BUTTON_Click(10)
    ElseIf KeyCode = vbKeyQ And Shift = 2 Then
        If BUTTON(11).Enabled Then Call BUTTON_Click(11)
    ElseIf KeyCode = vbKeyP And Shift = 2 Then
'        If BUTTON(12).Enabled Then Call BUTTON_Click(12)
    ElseIf KeyCode = vbKeyY And Shift = 2 Then
'        If BUTTON(13).Enabled Then Call BUTTON_Click(13)
    End If


Exit Sub
Form_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_KeyDown of Form Deladd", vbInformation, head
End Sub


Public Sub QUERY_MODE()
On Error GoTo query_mode_Error

    Opt = " "
    Set adoPrimaryRS = New Recordset
    adoPrimaryRS.Open "select SLCODE,SLNAME,CNAME,ADD1,ADD2,ADD3,CITY,PIN,delcode,TinNo,CStNo,Phone,gstinno,gststatecode,Pan from ig_DELADD order by SLCODE", DB, adOpenStatic, adLockOptimistic
    If Not adoPrimaryRS.EOF Then
        txtfields(8).Text = IIf(IsNull(adoPrimaryRS("DELCODE")), "", adoPrimaryRS("DELCODE"))
        stbar.Panels(2).Text = "Record " & CStr(adoPrimaryRS.AbsolutePosition) & "  of  " & CStr(adoPrimaryRS.RecordCount)
    Else
        stbar.Panels(2).Text = "No Records Found"
        MsgBox "No Records Found", vbInformation, head
    End If
    
    Call bindcontls

    Set rsstate = New Recordset
    rsstate.Open "select name as statename from ig_state where gststatecode='" & IIf(IsNull(adoPrimaryRS("gststatecode")), 0, adoPrimaryRS("gststatecode")) & "'", DB, adOpenStatic, adLockOptimistic
    If rsstate.RecordCount > 0 Then
    txtfields(13).Text = rsstate("statename")
    End If
    
    
    If adoPrimaryRS.RecordCount > 0 Then
    'Call NEWFORM(BUTTON, 67)
    Call NEWFORM(BUTTON, GSNO)
    
    
    Else
    Call Norecfound(BUTTON)
    End If
    If adoPrimaryRS.RecordCount = 0 Then
        BUTTON(5).Enabled = False
        BUTTON(6).Enabled = False
        BUTTON(7).Enabled = False
        BUTTON(8).Enabled = False
        stbar.Panels(2).Text = "No Records Found"
    Else
        Call FIR(BUTTON)
    End If
    desc.Caption = "Query"
    Call disablcontls

Exit Sub
query_mode_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure query_mode of Form Deladd", vbInformation, head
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
Frame1.Enabled = False

Exit Sub
disablcontls_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure disablcontls of Form Deladd", vbInformation, head
End Sub
Public Sub ENABLCONTLS()
Frame1.Enabled = True
For Each c In Me.Controls
    If TypeOf c Is TextBox Then
        c.Locked = False
    End If
Next
End Sub
Private Sub Form_Resize()
On Error Resume Next
stbar.Panels(2).Width = Me.Width - Val(stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)
End Sub

Private Sub lovcancel_Click()
On Error GoTo lovcancel_Click_Error

    stbar.Panels(2).Text = ""
    Buttonframe.Enabled = True
    Frame3.Visible = False
    SSTab1.Visible = True
    Frame1.Enabled = True
    'Command1.Visible = True
    DB.RollbackTrans
    Call QUERY_MODE
    BUTTON(0).Enabled = True
    BUTTON(0).SetFocus

Exit Sub
lovcancel_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovcancel_Click of Form Deladd", vbInformation, head
End Sub
Private Sub lovok_Click()
    
On Error GoTo lovok_Click_Error

    Frame3.Visible = False
    SSTab1.Visible = True
    Buttonframe.Enabled = True
    Frame3.Visible = False
    SSTab1.Visible = True
    If Opt = "add" Then
        Set sl = New Recordset
        sl.Open "SELECT ADD1,ADD2,ADD3,CITY,PIN FROM fa_slmas WHERE SLCODE='" & Ksldesc1.Code & "'", DB
        txtfields(0).Text = Ksldesc1.Code
        txtfields(1).Text = Ksldesc1.Description
        s = "DA"
        Set Rs = New Recordset
        Rs.Open "select max(CAST(substring(delcode,3,5) AS NUMERIC)) from ig_deladd where delcode like '" & d & "%' ", DB, adOpenStatic, adLockBatchOptimistic
           
           If Not (Rs.BOF Or IsNull(Rs(0))) Then
                  If Val(Rs(0)) < 9 Then
                       txtfields(8).Text = s & "00" & Val(Rs(0)) + 1
                  ElseIf Val(Rs(0)) < 99 Then
                       txtfields(8).Text = s & "0" & Val(Rs(0)) + 1
                  Else
                       txtfields(8).Text = s & Val(Rs(0)) + 1
                  End If
           Else
                 txtfields(8).Text = s & "001"
           End If
           
           
'        TXTFIELDS(3).Text = IIf(IsNull(sl("ADD1")), "", sl("add1"))
'        TXTFIELDS(4).Text = IIf(IsNull(sl("ADD2")), "", sl("ADD2"))
'        TXTFIELDS(5).Text = IIf(IsNull(sl("ADD3")), "", sl("ADD3"))
'        TXTFIELDS(6).Text = IIf(IsNull(sl("CITY")), "", sl("CITY"))
'        TXTFIELDS(7).Text = IIf(IsNull(sl("PIN")), "", sl("PIN"))
        'da = ""
        Set sl = Nothing
        txtfields(2).SetFocus
        Exit Sub
    ElseIf Opt = "add" Then
        txtfields(0).Text = ""
        txtfields(1).Text = ""
        txtfields(0).Text = Ksldesc1.Code
        txtfields(1).Text = Ksldesc1.Description
        txtfields(2).SetFocus
        Exit Sub
    End If
    
    If Opt = "mod" Then
        Select Case Ksldesc1.listfield1
            Case "SLCODE"
                txtfields(0).Text = Ksldesc1.Code
                txtfields(1).Text = Ksldesc1.Description
                txtfields(2).Text = ""
                txtfields(3).Text = ""
                txtfields(4).Text = ""
                txtfields(5).Text = ""
                txtfields(6).Text = ""
                txtfields(7).Text = ""
                txtfields(9).Text = ""
                txtfields(10).Text = ""
                txtfields(2).SetFocus
            Case "CNAME"
                txtfields(2).Text = Ksldesc1.Code
                Set SLC = New Recordset
                SLC.Open "SELECT ADD1,ADD2,ADD3,CITY,PIN,delcode,TINNO,CSTNO,Phone,Pan FROM IG_DELADD WHERE SLCODE='" & Trim(txtfields(0).Text) & "' AND SLNAME='" & Trim(txtfields(1).Text) & "' AND CNAME='" & Ksldesc1.Code & "'", DB, adOpenStatic
                Set adoPrimaryRS = New Recordset
                adoPrimaryRS.Open "SELECT * FROM IG_DELADD WHERE SLCODE='" & Trim(txtfields(0).Text) & "' AND SLNAME='" & Trim(txtfields(1).Text) & "' AND CNAME='" & Ksldesc1.Code & "'", DB, adOpenStatic, adLockBatchOptimistic
                txtfields(3).Text = SLC("ADD1")
                txtfields(4).Text = SLC("ADD2")
                txtfields(5).Text = SLC("ADD3")
                txtfields(6).Text = SLC("CITY")
                txtfields(7).Text = SLC("PIN")
                txtfields(8).Text = SLC("delcode")
                txtfields(9).Text = SLC("TINNO")
                txtfields(10).Text = SLC("CSTNO")
                txtfields(11).Text = SLC("Phone")
                txtfields(15).Text = SLC("PAN")
                txtfields(7).SetFocus
                
        End Select
    ElseIf Opt = "del" Then
    Select Case Ksldesc1.listfield1
        Case "SLCODE"
                txtfields(0).Text = Ksldesc1.Code
                txtfields(1).Text = Ksldesc1.Description
                txtfields(2).Text = ""
                txtfields(3).Text = ""
                txtfields(4).Text = ""
                txtfields(5).Text = ""
                txtfields(6).Text = ""
                txtfields(7).Text = ""
                txtfields(9).Text = ""
                txtfields(10).Text = ""
                txtfields(2).SetFocus
            Case "CNAME"
                txtfields(2).Text = Ksldesc1.Code
                Set SLC = New Recordset
                SLC.Open "SELECT ADD1,ADD2,ADD3,CITY,PIN,delcode,TINNO,CSTNO,Phone,PAN FROM IG_DELADD WHERE SLCODE='" & Trim(txtfields(0).Text) & "' AND SLNAME='" & Trim(txtfields(1).Text) & "' AND CNAME='" & Ksldesc1.Code & "'", DB, adOpenStatic
                txtfields(3).Text = SLC("ADD1")
                txtfields(4).Text = SLC("ADD2")
                txtfields(5).Text = SLC("ADD3")
                txtfields(6).Text = SLC("CITY")
                txtfields(7).Text = SLC("PIN")
                txtfields(8).Text = SLC("delcode")
                txtfields(9).Text = SLC("TINNO")
                txtfields(10).Text = SLC("CSTNO")
                txtfields(11).Text = SLC("Phone")
                txtfields(15).Text = SLC("PAN")
                stbar.Panels(2).Text = "Choose either SAVE or CANCEL Button "
                txtfields(7).SetFocus
            
'            TXTFIELDS(0).Text = Ksldesc1.Code
'            TXTFIELDS(1).Text = Ksldesc1.Description
'            TXTFIELDS(2).Text = ""
'            TXTFIELDS(3).Text = ""
'            TXTFIELDS(4).Text = ""
'            TXTFIELDS(5).Text = ""
'            TXTFIELDS(6).Text = ""
'            TXTFIELDS(7).Text = ""
'            Call ENABLCONTLS
'            Frame3.Visible = False
'            SSTab1.Visible = True
'            Buttonframe.Enabled = True
'            Frame3.Visible = False
'            TXTFIELDS(2).SetFocus
'         Case "CNAME"
'            TXTFIELDS(2).Text = Ksldesc1.Code
'            Set SLC = New Recordset
'            SLC.Open "SELECT ADD1,ADD2,ADD3,CITY,PIN FROM IG_DELADD WHERE SLCODE='" & Trim(TXTFIELDS(0).Text) & "' AND SLNAME='" & Trim(TXTFIELDS(1).Text) & "' AND CNAME='" & Ksldesc1.Code & "'", DB, adOpenStatic
'            TXTFIELDS(3).Text = SLC("ADD1")
'            TXTFIELDS(4).Text = SLC("ADD2")
'            TXTFIELDS(5).Text = SLC("ADD3")
'            TXTFIELDS(6).Text = SLC("CITY")
'            TXTFIELDS(7).Text = SLC("PIN")
'            Call disablcontls
            
           ' BUTTON(9).SetFocus
    End Select
    End If

Exit Sub
lovok_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovok_Click of Form Deladd", vbInformation, head
End Sub
Private Sub txtFields_GotFocus(Index As Integer)

On Error GoTo txtFields_GotFocus_Error


If Opt = "add" Or Opt = "mod" Or Opt = "del" Then
    Select Case Index
    Case 0
        stbar.Panels(2).Text = "Enter a maximum of 3 Characters"
    Case 1
        stbar.Panels(2).Text = "Enter a maximum of 50 Characters"
    Case 2
        stbar.Panels(2).Text = "Enter a maximum of 25 Characters"
        If Opt = "mod" Or Opt = "del" Then
            SSTab1.Visible = False
            Frame3.Visible = True
            Frame3.ZOrder
            Buttonframe.Enabled = False
            listlb.Caption = "Company Name"
            Ksldesc1.conn = connectstring
            Ksldesc1.table = "ig_deladd WHERE SLNAME='" & Trim(txtfields(1).Text) & "'"
            Ksldesc1.listfield1 = "CNAME"
            Ksldesc1.listfield2 = "SLNAME"
            Ksldesc1.SetFocus
            stbar.Panels(2).Text = "Select Company Name from the List"
        End If
        
    Case 3
        stbar.Panels(2).Text = "Enter a maximum of 35 Characters"
    Case 4
        stbar.Panels(2).Text = "Enter a maximum of 35 Characters"
    Case 5
        stbar.Panels(2).Text = "Enter a maximum of 35 Characters"
    Case 8
        stbar.Panels(2).Text = "Enter a maximum of 10 Characters "
    Case 6
        stbar.Panels(2).Text = "Enter a maximum of 30 Characters "
    Case 7
        stbar.Panels(2).Text = "Enter a maximum of 6 Characters "
    Case 9
        stbar.Panels(2).Text = "Enter TinNo maximum of 15 Characters"
    Case 10
        stbar.Panels(2).Text = "Enter CstNo maximum of 15 Characters"

    End Select
End If

Exit Sub
txtFields_GotFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields_GotFocus of Form Deladd", vbInformation, head
End Sub
Private Sub TXTFIELDS_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo TXTFIELDS_KeyPress_Error

    'Call ToUpCase(txtfields(Index), KeyAscii, 3)

    Select Case Index
    Case 0
        Call ToAlphaNumber(txtfields(Index), 3, KeyAscii)
    Case 8
         Call ToAlphaNumber(txtfields(Index), 10, KeyAscii)
    Case 2
         Call ToAlphaNumber(txtfields(Index), 30, KeyAscii)
    Case 6
        Call ToAlphaNumber(txtfields(Index), 30, KeyAscii)
    Case 7
        If Len(txtfields(Index).Text) = 3 And KeyAscii <> 8 Then
           iKeyAscii = KeyAscii
           KeyAscii = 0
           KeyAscii = 32
           SendKeys Chr(iKeyAscii)
        Else
           Call ToNumNew(txtfields(Index), 7, KeyAscii)
        End If
    Case 9
        Call ToNumNew(txtfields(Index), 15, KeyAscii)
    Case 10
        Call ToAlphaNumber(txtfields(Index), 15, KeyAscii)
    Case 15
        Call ToAlphaNumber(txtfields(Index), 10, KeyAscii)
        
        If (Len(txtfields(Index))) < 5 Then
            If Not ((KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122)) Then
                If KeyAscii <> 8 Then
                    MsgBox "First character to Fifth character of GST Number should be Alphabet", vbInformation, head
                    KeyAscii = 0
                End If
            End If
        End If
        
        If (Len(txtfields(Index))) >= 5 And (Len(txtfields(Index))) < 9 Then
            If Not ((KeyAscii >= 48 And KeyAscii <= 57)) Then
                If KeyAscii <> 8 Then
                    MsgBox "Sixth character to ninth character of GST Number should be Numeric", vbInformation, head
                    KeyAscii = 0
                End If
            End If
        End If
        
        If (Len(txtfields(Index))) = 10 Then
            If Not ((KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122)) Then
                KeyAscii = 0
                MsgBox "Tenth character of GST Number should be Alhabet", vbInformation, head
            End If
        End If
    Case 14
    If (Len(txtfields(Index))) < 2 Then
            If Not (KeyAscii >= 48 And KeyAscii <= 57) Then
                If KeyAscii <> 8 Then
                    MsgBox "First two characters of GST Number should be numeric", vbInformation, head
                    KeyAscii = 0
                End If
            End If
        End If
        
        
        If (Len(txtfields(Index))) >= 2 And (Len(txtfields(Index))) < 7 Then
            If Not ((KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122)) Then
                If KeyAscii <> 8 Then
                    MsgBox "Third character to Seventh character of GST Number should be Alphabet", vbInformation, head
                    KeyAscii = 0
                End If
            End If
        End If
        
        If (Len(txtfields(Index))) >= 7 And (Len(txtfields(Index))) < 11 Then
            If Not ((KeyAscii >= 48 And KeyAscii <= 57)) Then
                If KeyAscii <> 8 Then
                    MsgBox "Eigth character to Eleventh character of GST Number should be Numeric", vbInformation, head
                    KeyAscii = 0
                End If
            End If
        End If
        
        If (Len(txtfields(Index))) = 11 Then
        If Not ((KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122)) Then
        KeyAscii = 0
        
        MsgBox "Twelth character of GST Number should be Alhabet", vbInformation, head
        End If
        End If
    End Select

Exit Sub
TXTFIELDS_KeyPress_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_KeyPress of Form Deladd", vbInformation, head
End Sub
Private Sub txtfields_LostFocus(Index As Integer)
On Error GoTo txtfields_LostFocus_Error

If Opt = "add" Or Opt = "mod" Then
    Select Case Index
    Case 15
        If txtfields(15).Text = "" Then
            txtfields(15).SetFocus
            Exit Sub
        End If
    Case 0
        If txtfields(0).Text <> "" Then
            Set Rs = New Recordset
            Rs.Open "select delcode from ig_deladd where delcode='" & txtfields(0).Text & "'", DB, adOpenStatic, adLockOptimistic
            If Rs.RecordCount > 0 Then
                MsgBox " The delivery Code already exists", vbInformation, head
                txtfields(0).Text = ""
                txtfields(0).SetFocus
                Exit Sub
            End If
        End If
        
      Case 2
        If Trim(txtfields(2).Text) = "" Then
            MsgBox " Entry Company Name", vbInformation, head
            txtfields(2).SetFocus
            Exit Sub
        End If
        
        If Trim(txtfields(2).Text) <> "" And Opt = "add" Then
            Set Rs = New Recordset
            Rs.Open "select Cname from ig_deladd where Cname='" & Trim(txtfields(2).Text) & "' and slcode='" & Trim(txtfields(0).Text) & "'", DB, adOpenStatic, adLockOptimistic
            If Rs.RecordCount > 0 Then
                MsgBox " The company name already exists this customer", vbInformation, head
                txtfields(2).Text = ""
                txtfields(2).SetFocus
                Exit Sub
            End If
        End If
        
 

     Case 3
        If txtfields(2).Text = "" Then
            MsgBox " Entry Address   ", vbInformation, head
            txtfields(2).SetFocus
            Exit Sub
        End If
    Case 6
        If txtfields(2).Text = "" Then
            MsgBox " Entry City     ", vbInformation, head
            txtfields(2).SetFocus
            Exit Sub
        End If
    
    Case 14
    If txtfields(12).Text <> "" And txtfields(15).Text <> "" Then
        If Len(txtfields(14).Text) <> 15 Then
            MsgBox "GST Number Should be 15 Characters!", vbCritical
            txtfields(14).Text = txtfields(12).Text & txtfields(15).Text
            txtfields(14).SetFocus
            Exit Sub
        End If
    End If
    
    
     End Select
End If

If Opt = "add" Or Opt = "mod" Then
    Select Case Index
    Case 10
        stbar.Panels(2).Text = "Choose either SAVE or Cancel Button"
        BUTTON(9).SetFocus
    End Select
End If

   If Index = 7 Then
        If Len(txtfields(Index).Text) < 7 And Len(txtfields(Index).Text) > 0 Then
           txtfields(Index).Text = ""
           MsgBox "Please enter valid Pincode", vbInformation, head
           txtfields(Index).SetFocus
           Exit Sub
        ElseIf Len(txtfields(Index).Text) = 7 And Len(txtfields(Index).Text) > 0 Then
           If Mid(txtfields(Index).Text, 4, 1) <> Chr(32) Then
                txtfields(Index).Text = ""
                MsgBox "Please enter valid Pincode", vbInformation, head
                txtfields(Index).SetFocus
                Exit Sub
            End If
        End If
    End If
    
    If Index = 7 Then
        If Opt = "add" Then
            txtfields(14).Text = txtfields(12).Text
        End If
    End If
    
Exit Sub
txtfields_LostFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_LostFocus of Form Deladd", vbInformation, head
End Sub
Private Sub txtFields_Validate(Index As Integer, Cancel As Boolean)
On Error GoTo txtFields_Validate_Error

If Opt = "add" Or Opt = "mod" Then
    Select Case Index
    
    Case 15
        If Len(txtfields(15)) > 10 Or txtfields(15).Text = "" Then
            MsgBox "Please Enter the Valid PAN No...!"
            txtfields(15).Text = ""
            txtfields(15).SetFocus
            Exit Sub
        Else
            txtfields(14).Text = txtfields(12).Text & txtfields(15)
            txtfields(14).SetFocus
        End If
 
    
    Case 14
        If Len(txtfields(14).Text) <> 15 Then
            MsgBox "The GST Number should be 15 digit...!"
            txtfields(14).SetFocus
            Exit Sub
        End If
    Case 0
    
    
     
        If Record_Exists("FA_SLMAS WHERE SLCODE LIKE 'D%'") = False Then Exit Sub
        Set rec = New Recordset
        rec.Open "select slcode,slname from FA_SLMAS WHERE  slcode='" & Trim(txtfields(0).Text) & "'", DB, adOpenStatic
        If rec.RecordCount > 0 Then
            txtfields(0).Text = rec("slcode")
            txtfields(1).Text = rec("slname")
            txtfields(8).SetFocus
            Exit Sub
        Else
            FLG = "a"
            stbar.Panels(2).Text = "Select Customer Code  from the List"
            LookUp.clear = True
            Call GetPartyType("SCRAP", "slcode")
            
            LookUp.query = "select slcode""Code"",slname""Description"",Add1 as Address, City,Agent_code from fa_slmas where slcode  " & PartyTypeStr & ""
            LookUp.DefCol = "Description"
            LookUp.ALIGN = "1200,3300,2500,2000"
            LookUp.Caption = "Customer Listing"
            LookUp.Show vbModal
            If LookUp.Cancel = False Then
            
                txtfields(0).Text = LookUp.Fields(0)
                txtfields(1).Text = LookUp.Fields(1)
               
                FLG = ""
                LookUp.clear = True
                
                 s = "DA"
            Set Rs = New Recordset
           '
           If UCase(CustId) = "SARANYA" Then
                'Rs.Open "SELECT MAX(delcod) from(select   case when  isnumeric(right(left(delcode,3) ,1))=0 then max(cast(substring(delcode,3,8)  as NUMERIC) )ELSE max(cast(substring(delcode,4,8) as NUMERIC)) end delcod from ig_deladds where delcode like '" & d & "%'  GROUP BY delcode) x ", DB, adOpenStatic, adLockBatchOptimistic
                Rs.Open "SELECT max(delcod) delcod FROM (SELECT max(cast(substring(delcode,3,8) as NUMERIC)) delcod FROM ig_deladd where delcode like '" & d & "%' and isnumeric(right(left(delcode,3) ,1))=1 GROUP BY delcode " & _
                        "  Union SELECT max(cast(substring(delcode,4,8) as NUMERIC))delcod FROM ig_deladd where delcode like '" & d & "%' and isnumeric(right(left(delcode,3) ,1))=0 GROUP BY delcode) a ", DB, adOpenStatic, adLockBatchOptimistic
           Else
                Rs.Open "select max(CAST(substring(delcode,3,5) AS NUMERIC)) from ig_deladd where delcode like '" & d & "%' ", DB, adOpenStatic, adLockBatchOptimistic
           End If
           
               If Not (Rs.BOF Or IsNull(Rs(0))) Then
                      If Val(Rs(0)) < 9 Then
                           txtfields(8).Text = s & "00" & Val(Rs(0)) + 1
                      ElseIf Val(Rs(0)) < 99 Then
                           txtfields(8).Text = s & "0" & Val(Rs(0)) + 1
                      Else
                           txtfields(8).Text = s & Val(Rs(0)) + 1
                      End If
               Else
                     txtfields(8).Text = s & "001"
               End If
    
            Set sl = Nothing
            txtfields(2).SetFocus
            Exit Sub
                
                
                
                
                txtfields(8).SetFocus
                Exit Sub
                        
            Else
                txtfields(0).Text = ""
                txtfields(1).Text = ""
                Cancel = True
                Exit Sub
            End If
        End If
            
    
'        If Trim(txtfields(0).Text) = "" Then
'            MsgBox "Carrier Code can't be Empty", vbInformation, head
'            Cancel = True
'            Exit Sub
'        End If
    Case 1
        If Trim(txtfields(1).Text) = "" Then
            MsgBox "Please Enter Carrier Name ", vbInformation, head
            Cancel = True
            Exit Sub
        End If
        
    Case 6
            LookUp.clear = True
            LookUp.query = "select a.NAME as [Area Name],b.NAME as [State Name],isnull(gststatecode,0) [GST State Code] from IG_AREA a,IG_STATE b where a.STATE_CODE=b.STATE_CODE"
            LookUp.DefCol = "Area Name"
            LookUp.ALIGN = "3300,3300"
            LookUp.Caption = "Area Name Listing"
            LookUp.Show vbModal
            If LookUp.Cancel = False Then
                txtfields(6).Text = LookUp.Fields(0)
                If LookUp.Fields(2) <> 0 Then
                    txtfields(12).Text = LookUp.Fields(2)
                    txtfields(14).Text = LookUp.Fields(2) 'GST No's first two digit no is statecode'
                Else
                    MsgBox "The Statecode is not mapped for this place...!"
                    txtfields(6).SetFocus
                    Exit Sub
                    txtfields(12).Text = ""
                    txtfields(14).Text = ""
                End If
                txtfields(13).Text = LookUp.Fields(1)
                
                LookUp.clear = True
            Else
                txtfields(6).Text = ""
            End If
            
    End Select
End If

Exit Sub
txtFields_Validate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_Validate of Form Deladd", vbInformation, head
End Sub
Public Sub ToAlphaNumber1(Ofld As Object, maxlen As Integer, KeyAscii As Integer)
On Error GoTo ToAlphaNumber1_Error

If Len(Ofld) < maxlen Then
   If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or _
           KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
           (KeyAscii >= 97 And KeyAscii <= 122) Or _
           KeyAscii = 32 Or KeyAscii = 45 Or KeyAscii = 95 Or _
           KeyAscii = 47 Or KeyAscii = 37 Or KeyAscii = 9 Or KeyAscii = 46) Then
           KeyAscii = 0
   End If
Else
   If Not (KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 13) Then KeyAscii = 0
End If

Exit Sub
ToAlphaNumber1_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ToAlphaNumber1 of Form Deladd", vbInformation, head
End Sub
Public Sub header(pg1 As Integer, c As Integer)
On Error GoTo header_Error

    Print #a, Chr(18)
    Print #a, Space(5) & Chr(27) & "E" & CENTRE(divname, 108, " ") & Chr(27) & "F" & Chr(15)
    Str = CStr(pdate) + Space(2)
    Print #a, Space(3) + "DELIVERY ADDRESS LISTING" + Space(115) + "Dt: " & Str + "Pg.:" & Padl(CStr(pg1), 3, " ")
    Print #a, Space(5) + String(160, "-")
    Print #a, Space(5) + "Code        Supplier Name"
    Print #a, Space(5) + "Company Name                   Address1                       Address2                       Address3                       City                         Pincode"
    Print #a, Space(5) + String(160, "-")

Exit Sub
header_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure header of Form Deladd", vbInformation, head
End Sub


