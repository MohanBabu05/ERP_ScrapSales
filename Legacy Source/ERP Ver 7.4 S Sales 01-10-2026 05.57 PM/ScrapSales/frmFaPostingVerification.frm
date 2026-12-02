VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmFaPostingVerification 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ACCOUNTS POSTING DETAILS"
   ClientHeight    =   5385
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10380
   LinkTopic       =   "Form6"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5385
   ScaleWidth      =   10380
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      Height          =   1035
      Left            =   120
      TabIndex        =   12
      Top             =   420
      Width           =   2925
      Begin VB.TextBox TxtBillNo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1050
         TabIndex        =   14
         Top             =   210
         Width           =   1425
      End
      Begin VB.TextBox TxtBillDt 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1035
         TabIndex        =   13
         Top             =   675
         Width           =   1425
      End
      Begin VB.Label Label1 
         Caption         =   "Bill No."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   150
         TabIndex        =   16
         Top             =   240
         Width           =   765
      End
      Begin VB.Label Label5 
         Caption         =   "Bill Date"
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
         Left            =   150
         TabIndex        =   15
         Top             =   720
         Width           =   855
      End
   End
   Begin VB.TextBox TxtPjvno 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   8760
      TabIndex        =   11
      Top             =   600
      Width           =   1425
   End
   Begin VB.TextBox TxtPjvdt 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   8775
      TabIndex        =   10
      Top             =   1065
      Width           =   1425
   End
   Begin VB.Frame Frame1 
      Height          =   3885
      Left            =   105
      TabIndex        =   0
      Top             =   1470
      Width           =   10260
      Begin VB.TextBox txtCredit 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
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
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000002&
         Height          =   390
         Left            =   8325
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   3375
         Width           =   1665
      End
      Begin VB.TextBox txtDebit 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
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
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000002&
         Height          =   390
         Left            =   6495
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   3375
         Width           =   1665
      End
      Begin VB.CommandButton cmdOK 
         Caption         =   "&OK"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   3645
         TabIndex        =   3
         Top             =   3360
         Width           =   1275
      End
      Begin MSDataGridLib.DataGrid grddatagrid 
         Height          =   3120
         Left            =   60
         TabIndex        =   1
         Top             =   180
         Width           =   10125
         _ExtentX        =   17859
         _ExtentY        =   5503
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         BackColor       =   16776960
         HeadLines       =   2
         RowHeight       =   22
         TabAction       =   1
         AllowAddNew     =   -1  'True
         AllowDelete     =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
      Begin VB.Label Label2 
         Caption         =   "Total"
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
         Left            =   5550
         TabIndex        =   8
         Top             =   3450
         Width           =   705
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         Caption         =   "######"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF8080&
         Height          =   240
         Left            =   120
         TabIndex        =   2
         Top             =   3435
         Width           =   735
      End
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00D5D5D5&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Accounts Posting Details"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   405
      Left            =   0
      TabIndex        =   9
      Top             =   -15
      Width           =   10410
   End
   Begin VB.Label Label9 
      Caption         =   "PJV Date"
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
      Left            =   7740
      TabIndex        =   7
      Top             =   1110
      Width           =   1035
   End
   Begin VB.Label Label7 
      Caption         =   "PJV No."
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
      Left            =   7740
      TabIndex        =   6
      Top             =   660
      Width           =   1035
   End
End
Attribute VB_Name = "frmFaPostingVerification"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rstdts As New ADODB.Recordset
Dim db As New ADODB.Connection

Dim sFAVocno As String
Dim sFAVocDt As String
Dim sFATC As String

Dim sFATrnType As String
Dim sFABillno As String
Dim sFABillDt As String

Dim bTally As Boolean

Public Property Let sVocno(strVocno As String)
    sFAVocno = strVocno
End Property
Public Property Let sVocdt(strVocdt As String)
    sFAVocDt = strVocdt
End Property

Public Property Let sTC(strTC As String)
    sFATC = strTC
End Property
Public Property Let sTrnType(strTrnType As String)
    sFATrnType = strTrnType
End Property
Public Property Let sBillNo(strBillNo As String)
    sFABillno = strBillNo
End Property
Public Property Let sBillDt(strBillDt As String)
    sFABillDt = strBillDt
End Property

Public Property Get bolTally()
    bolTally = bTally
End Property


Private Sub cmdOK_Click()
  If UCase(CustId) <> "JTCL" Then
    If Val(txtDebit.Text) = Val(txtCredit.Text) And Val(txtDebit.Text) <> 0 And Val(txtCredit.Text) Then
        bTally = True
    Else
        bTally = False
    End If
    Else
    If UCase(CustId) = "JTCL" Then
    bTally = True
    End If
    
   End If
    Unload Me
    
End Sub

Private Sub Form_Load()
    Set db = New Connection
    db.CursorLocation = adUseClient
    db.Open connectstring
    
    Call Loadfarecord
    
End Sub

Private Sub Loadfarecord()

    Set FaPara = New ADODB.Recordset
    FaPara.Open "Select isnull(salapp,'N')Purapp from Fa_paraM", db
    
    TxtBillNo.Text = sFABillno
    TxtBillDt.Text = sFABillDt
    TxtPjvno.Text = sFAVocno
    TxtPjvdt.Text = sFAVocDt
    
    If FaPara(0) = "Y" And sFATrnType = "PU" Then
    
        Set rstdts = New ADODB.Recordset
        
        strQry = "SELECT a.GLCODE as 'A/c Code',b.glhead as 'Account Head',isnull(a.DEBIT,0) as Debit,isnull(a.CREDIT,0) as Credit FROM FA_PURJVLINE a ,fa_glmas b"
        strQry = strQry & " WHERE a.GLCODE=b.glcode and"
        strQry = strQry & " a.tc=" & sFATC & " AND a.DIVCODE='" & divcode & "' AND a.VOCNO IN (" & sFAVocno & ") "
        strQry = strQry & " AND a.VOCDT BETWEEN '" & Format(yfdate, "yyyy-MM-dd") & "' AND '" & Format(yldate, "yyyy-MM-dd") & "'"
        strQry = strQry & " Union All"
        strQry = strQry & " SELECT a.GLCODE,b.Slname,isnull(a.DEBIT,0) as Debit,isnull(a.CREDIT,0) as Credit FROM FA_PURJVLINE a ,fa_Slmas b"
        strQry = strQry & " WHERE a.GLCODE=b.Slcode and"
        strQry = strQry & " a.tc=" & sFATC & " AND a.DIVCODE='" & divcode & "' AND a.VOCNO IN (" & sFAVocno & ") "
        strQry = strQry & " AND a.VOCDT BETWEEN '" & Format(yfdate, "yyyy-MM-dd") & "' AND '" & Format(yldate, "yyyy-MM-dd") & "' ORDER BY CREDIT DESC"

    ElseIf sFATrnType = "PU" Then
    
        Set rstdts = New ADODB.Recordset
        
        strQry = "SELECT a.GLCODE as 'A/c Code',b.glhead as 'Account Head',isnull(a.DEBIT,0) as Debit,isnull(a.CREDIT,0) as Credit FROM FA_CGTRN a ,fa_glmas b"
        strQry = strQry & " WHERE a.GLCODE=b.glcode and"
        strQry = strQry & " a.tc=" & sFATC & " AND a.DIVCODE='" & divcode & "' AND a.VOCNO IN (" & sFAVocno & ") "
        strQry = strQry & " AND a.VOCDT BETWEEN '" & Format(yfdate, "yyyy-MM-dd") & "' AND '" & Format(yldate, "yyyy-MM-dd") & "'"
        strQry = strQry & " Union All"
        strQry = strQry & " SELECT a.SLCODE,b.Slname,isnull(a.DEBIT,0) as Debit,isnull(a.CREDIT,0) as Credit FROM FA_CSTRN a ,fa_Slmas b"
        strQry = strQry & " WHERE a.SLCODE=b.Slcode and"
        strQry = strQry & " a.tc=" & sFATC & " AND a.DIVCODE='" & divcode & "' AND a.VOCNO IN (" & sFAVocno & ") "
        strQry = strQry & " AND a.VOCDT BETWEEN '" & Format(yfdate, "yyyy-MM-dd") & "' AND '" & Format(yldate, "yyyy-MM-dd") & "' ORDER BY CREDIT DESC"
        
    End If
    
    If sFATrnType = "SA" Or sFATrnType = "SR" Then
        
        Label7.Caption = "Voc. No."
        Label9.Caption = "Voc. Dt."
        Frame2.Visible = False

        Set rstdts = New ADODB.Recordset
        'sFATC = 66
        strQry = "SELECT a.GLCODE as 'A/c Code',b.glhead as 'Account Head',isnull(a.DEBIT,0) as Debit,isnull(a.CREDIT,0) as Credit FROM FA_SALJVLINE a ,fa_glmas b"
        strQry = strQry & " WHERE a.GLCODE=b.glcode and"
        strQry = strQry & " a.tc=" & sFATC & " AND a.TRNTYPE='" & sFATrnType & "' AND a.DIVCODE='" & divcode & "' AND a.VOCNO IN (" & sFAVocno & ") "
        strQry = strQry & " AND a.VOCDT BETWEEN '" & Format(yfdate, "yyyy-MM-dd") & "' AND '" & Format(yldate, "yyyy-MM-dd") & "'"
        strQry = strQry & " Union All"
        strQry = strQry & " SELECT a.GLCODE,b.Slname,isnull(a.DEBIT,0) as Debit,isnull(a.CREDIT,0) as Credit FROM FA_SALJVLINE a ,fa_Slmas b"
        strQry = strQry & " WHERE a.GLCODE=b.Slcode and"
        strQry = strQry & " a.tc=" & sFATC & "  AND a.TRNTYPE='" & sFATrnType & "'  AND a.DIVCODE='" & divcode & "' AND a.VOCNO IN (" & sFAVocno & ") "
        strQry = strQry & " AND a.VOCDT BETWEEN '" & Format(yfdate, "yyyy-MM-dd") & "' AND '" & Format(yldate, "yyyy-MM-dd") & "' ORDER BY CREDIT DESC"
        
    End If
    
    
    rstdts.Open strQry, db, adOpenForwardOnly, adLockReadOnly
    Set grdDataGrid.DataSource = Nothing
    Set grdDataGrid.DataSource = rstdts
    
    txtDebit.Text = ""
    txtCredit.Text = ""
    
    If rstdts.RecordCount > 0 Then rstdts.MoveFirst
    Do While Not rstdts.EOF
        txtDebit.Text = Format(Val(txtDebit.Text) + rstdts("Debit"), "##0.00")
        txtCredit.Text = Format(Val(txtCredit.Text) + rstdts("Credit"), "##0.00")
        rstdts.MoveNext
    Loop
    
    Call GridAllign
    
    If Val(txtDebit.Text) = Val(txtCredit.Text) Then
        lblStatus.Caption = "Debit and Credit are Tallied"
    Else
        lblStatus.Caption = "Debit and Credit are not Tallied"
    End If
    
End Sub

Private Sub GridAllign()

    grdDataGrid.Columns(0).Width = 1500
    grdDataGrid.Columns(1).Width = 4500
    grdDataGrid.Columns(2).Width = 1795
    grdDataGrid.Columns(3).Width = 1795
    
    grdDataGrid.Columns(2).Caption = "                              Debit"
    grdDataGrid.Columns(2).NumberFormat = "##0.00"
    grdDataGrid.Columns(3).Caption = "                             Credit"
    grdDataGrid.Columns(3).NumberFormat = "##0.00"
    
    grdDataGrid.Columns(2).Alignment = dbgRight
    grdDataGrid.Columns(3).Alignment = dbgRight
    
    
    

End Sub

Private Sub Form_Unload(Cancel As Integer)
    If UCase(CustId) <> "JTCL" Then
    If Val(txtDebit.Text) = Val(txtCredit.Text) And Val(txtDebit.Text) <> 0 And Val(txtCredit.Text) Then
        bTally = True
    Else
        bTally = False
    End If
    Else
    
    If UCase(CustId) = "JTCL" Then
    bTally = True
    End If
    End If
    Unload Me
    
End Sub
