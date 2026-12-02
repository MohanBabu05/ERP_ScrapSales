VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Form1 
   Caption         =   "Activity Wise Report"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8595
   ScaleWidth      =   11880
   WindowState     =   2  'Maximized
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   375
      Left            =   2700
      TabIndex        =   18
      Top             =   5010
      Width           =   5685
      _ExtentX        =   10028
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Cancel"
      Height          =   525
      Left            =   5115
      TabIndex        =   7
      Top             =   5535
      Width           =   1245
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Ok"
      Height          =   525
      Left            =   3375
      TabIndex        =   6
      Top             =   5535
      Width           =   1245
   End
   Begin VB.Frame Frame1 
      Height          =   5100
      Left            =   1770
      TabIndex        =   8
      Top             =   1095
      Width           =   7005
      Begin VB.Frame Frame2 
         Height          =   555
         Left            =   930
         TabIndex        =   19
         Top             =   3240
         Width           =   5625
         Begin VB.OptionButton Option2 
            Caption         =   "Finished Date"
            Height          =   255
            Left            =   2910
            TabIndex        =   21
            Top             =   240
            Width           =   2295
         End
         Begin VB.OptionButton Option1 
            Caption         =   "By Shedule"
            Height          =   255
            Left            =   270
            TabIndex        =   20
            Top             =   240
            Width           =   1605
         End
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Height          =   315
         Left            =   2145
         TabIndex        =   2
         Top             =   1515
         Width           =   4440
         _ExtentX        =   7832
         _ExtentY        =   556
         _Version        =   393216
         Text            =   "DataCombo1"
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   3
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   2175
         TabIndex        =   0
         Top             =   735
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         _Version        =   393216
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
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Index           =   0
         Left            =   2160
         TabIndex        =   13
         Top             =   735
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   22872065
         CurrentDate     =   36193
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   3
         EndProperty
         Height          =   315
         Index           =   1
         Left            =   2175
         TabIndex        =   1
         Top             =   1125
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         _Version        =   393216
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
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Index           =   1
         Left            =   2190
         TabIndex        =   14
         Top             =   1125
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   22872065
         CurrentDate     =   36193
      End
      Begin MSDataListLib.DataCombo DataCombo2 
         Height          =   315
         Left            =   2160
         TabIndex        =   3
         Top             =   1935
         Width           =   4410
         _ExtentX        =   7779
         _ExtentY        =   556
         _Version        =   393216
         Text            =   "DataCombo1"
      End
      Begin MSDataListLib.DataCombo DataCombo3 
         Height          =   315
         Left            =   2145
         TabIndex        =   4
         Top             =   2355
         Width           =   4440
         _ExtentX        =   7832
         _ExtentY        =   556
         _Version        =   393216
         Text            =   "DataCombo1"
      End
      Begin MSDataListLib.DataCombo DataCombo4 
         Height          =   315
         Left            =   2145
         TabIndex        =   5
         Top             =   2820
         Width           =   4470
         _ExtentX        =   7885
         _ExtentY        =   556
         _Version        =   393216
         Text            =   "DataCombo1"
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "From Main.Type"
         Height          =   195
         Index           =   5
         Left            =   840
         TabIndex        =   17
         Top             =   2355
         Width           =   1140
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "To Main.type"
         Height          =   195
         Index           =   4
         Left            =   840
         TabIndex        =   16
         Top             =   2820
         Width           =   930
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         Caption         =   "Activity Wise Schedlue "
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   30
         TabIndex        =   15
         Top             =   120
         Width           =   6930
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "To Department"
         Height          =   195
         Index           =   3
         Left            =   840
         TabIndex        =   12
         Top             =   1950
         Width           =   1065
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "From Department"
         Height          =   195
         Index           =   2
         Left            =   840
         TabIndex        =   11
         Top             =   1515
         Width           =   1215
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "To Date"
         Height          =   195
         Index           =   1
         Left            =   870
         TabIndex        =   10
         Top             =   1185
         Width           =   585
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "From Date"
         Height          =   195
         Index           =   0
         Left            =   870
         TabIndex        =   9
         Top             =   795
         Width           =   735
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Count1 As Integer
Dim Pg As Integer
Dim a As Integer
Dim Rs As Recordset
Dim Result As Recordset
Dim DB As Connection

Private Sub Command1_Click()
ProgressBar1.Min = 0
ProgressBar1.value = 0
            Screen.MousePointer = 11
            Set rep = New Report.ReportView
            a = FreeFile
            Dim pg1 As Integer
            Dim c As Integer
            Dim pl As Integer
            Pg = 1
            c = 0
            Close
            Open "c:\mmsmaintenancetype.txt" For Output As #a
            Call PRNHEAD
            FDEPCODE = Trim(Mid$(DataCombo1.Text, 1, InStr(DataCombo1.Text, "-") - 1))
            LDEPCODE = Trim(Mid$(DataCombo2.Text, 1, InStr(DataCombo2.Text, "-") - 1))
            FMNTYPE = Trim(Mid$(DataCombo3.Text, InStr(DataCombo3.Text, "-") + 1, Len(DataCombo3.Text)))
            LMNTYPE = Trim(Mid$(DataCombo4.Text, InStr(DataCombo4.Text, "-") + 1, Len(DataCombo4.Text)))
            Set Rs = New Recordset
            If Option1.value = True Then
                Rs.Open "select distinct b.mn_type,f.description as mndes from mm_schhd a,mm_schdt b,in_dep c,mm_macno d,MM_MACASS e,MM_MNTTYPE f, mm_pmjcdt G,mm_pmjchd t where a.divcode = b.divcode and a.yearmon = b.yearmon and  a.sch_no = b.sch_no and a.depcode = c.depcode and a.mac_no = d.mac_no and b.SASS_CODE = e.SASS_CODE and b.MN_TYPE = f.MN_TYPE AND G.divcode = a.divcode and G.SASS_CODE = B.SASS_CODE AND G.MN_TYPE = B.MN_TYPE AND a.sch_dt between '" & Format(MaskEdBox1(0).Text, "YYYY/MM/DD") & "' and '" & Format(MaskEdBox1(1).Text, "YYYY/MM/DD") & "'  and b.FINISHED_DT is not null and a.depcode BETWEEN  '" & FDEPCODE & "' AND '" & LDEPCODE & "'  AND B.MN_TYPE BETWEEN '" & FMNTYPE & "' AND '" & LMNTYPE & "'  and d .mac_code = e.mac_code  and t .sch_no = b.sch_no AND t .jc_no = g.jc_no order by 1,2", DB, adOpenStatic
            Else
                Rs.Open "select distinct b.mn_type,f.description as mndes from mm_schhd a,mm_schdt b,in_dep c,mm_macno d,MM_MACASS e,MM_MNTTYPE f, mm_pmjcdt G,mm_pmjchd t where a.divcode = b.divcode and a.yearmon = b.yearmon and  a.sch_no = b.sch_no and a.depcode = c.depcode and a.mac_no = d.mac_no and b.SASS_CODE = e.SASS_CODE and b.MN_TYPE = f.MN_TYPE AND G.divcode = a.divcode and G.SASS_CODE = B.SASS_CODE AND G.MN_TYPE = B.MN_TYPE AND B.FINISHED_DT between '" & Format(MaskEdBox1(0).Text, "YYYY/MM/DD") & "' and '" & Format(MaskEdBox1(1).Text, "YYYY/MM/DD") & "'  and b.FINISHED_DT is NOT null and a.depcode BETWEEN  '" & FDEPCODE & "' AND '" & LDEPCODE & "'  AND B.MN_TYPE BETWEEN '" & FMNTYPE & "' AND '" & LMNTYPE & "'  and d .mac_code = e.mac_code  and t .sch_no = b.sch_no AND t .jc_no = g.jc_no order by 1,2", DB, adOpenStatic
            End If
            If Rs.RecordCount <= 0 Then
                Close #a
                MsgBox "No Record Found", vbInformation, head
                Screen.MousePointer = 0
                Exit Sub
            End If
            ProgressBar1.Max = Rs.RecordCount
            Do While Not Rs.EOF
                Print #a, Space(5); Padr(Rs("MNDES"), 20, " ")
                Print #a,
                ProgressBar1.value = ProgressBar1.value + 1
                Count1 = cont1 + 2
                If Count1 >= 61 Then
                    Pg = Pg + 1
                    Print #a, Space(5); String(80, "-")
                    Print #a, Space(5); Chr(12)
                    Call PRNHEAD
                End If
                Set rs1 = New Recordset
                If Option1.value = True Then
                    rs1.Open "select  A.SCH_NO,E.SCH_DT,A.MAC_NO,CLOSE_DT,STATUS,A.DEPCODE,A.YEARMON, FINISHED_DT ,b.remarks from mm_pmjchd a,mm_pmjcdt b,mm_mnttype c,mm_schhd d,MM_SCHDT  E where E.MN_TYPE=C.MN_TYPE AND B.MN_TYPE=E.MN_TYPE AND D.YEARMON=E.YEARMON AND D.SCH_NO=E.SCH_NO AND D.DIVCODE=E.DIVCODE AND a.yearmon=d.yearmon  and a.depcode=d.depcode and a.divcode=d.divcode and a.mac_no=d.mac_no and a.sch_no=d.sch_no and b.mn_type=c.mn_type and FINISHED_DT IS NOT NULL AND a.divcode=b.divcode and a.jc_no=b.jc_no and E.SCH_DT between '" & Format(MaskEdBox1(0), "yyyy/mm/dd") & "' and '" & Format(MaskEdBox1(1), "yyyy/mm/dd") & "' and a.depcode between '" & FDEPCODE & "' and '" & LDEPCODE & "' and b.mn_type between '" & Rs("mn_type") & "' and '" & Rs("mn_type") & "' and a.divcode='" & DIVCODE & "' order by d.sch_no", DB, adOpenStatic
                Else
                    rs1.Open "select  A.SCH_NO,E.SCH_DT,A.MAC_NO,CLOSE_DT,STATUS,A.DEPCODE,A.YEARMON, FINISHED_DT ,b.remarks from mm_pmjchd a,mm_pmjcdt b,mm_mnttype c,mm_schhd d,MM_SCHDT  E where E.MN_TYPE=C.MN_TYPE AND B.MN_TYPE=E.MN_TYPE AND D.YEARMON=E.YEARMON AND D.SCH_NO=E.SCH_NO AND D.DIVCODE=E.DIVCODE AND a.yearmon=d.yearmon  and a.depcode=d.depcode and a.divcode=d.divcode and a.mac_no=d.mac_no and a.sch_no=d.sch_no and b.mn_type=c.mn_type and FINISHED_DT IS NOT NULL AND a.divcode=b.divcode and a.jc_no=b.jc_no and FINISHED_DT between '" & Format(MaskEdBox1(0), "yyyy/mm/dd") & "' and '" & Format(MaskEdBox1(1), "yyyy/mm/dd") & "' and a.depcode between '" & FDEPCODE & "' and '" & LDEPCODE & "' and b.mn_type between '" & Rs("mn_type") & "' and '" & Rs("mn_type") & "' and a.divcode='" & DIVCODE & "' order by d.sch_no", DB, adOpenStatic
                End If
                Do While Not rs1.EOF
                    Set rsname = New Recordset
                    rsname.Open "select description from mm_macno where mac_no='" & rs1("mac_no") & "' and depcode='" & rs1("depcode") & "'", DB
                    Set strs = New Recordset
                    strs.Open "SELECT CASE WHEN STaTUS='C' THEN 'Not Done' else 'Completed' end FROM MM_SCHDT WHERE YEARMON=" & rs1("YEARMON") & " AND SCH_NO=" & rs1("SCH_NO") & "", DB
                    Print #a, Space(7); Padl(rs1("sch_no"), 4, " "); Space(2); Padl(Format(rs1("sch_dt"), "dd/mm/yy"), 8, " "); Space(3); Padr(rs1("mac_no"), 5, " "); Space(2); Padr(rsname("description"), 20, " "); Padr(Format(rs1("FINISHED_DT"), "DD/MM/YY"), 10, " "); Space(3); Padr(strs(0), 10, " "); Padr(rs1("remarks"), 13, " ")
                    Count1 = Count1 + 1
                    If Count1 >= 61 Then
                        Pg = Pg + 1
                        Print #a, Space(5); String(80, "-")
                        Print #a, Space(5); Chr(12)
                        Call PRNHEAD
                    End If
                    rs1.MoveNext
                Loop
            Rs.MoveNext
            Loop
            Print #a, Space(5); String(80, "-")
            Print #a, Chr(12)
            Close #a
            Open "c:\mt.bat" For Output As #a
            Print #a, "cd\"
            Print #a, "c:"
            Print #a, "cd\"
            Print #a, "type mmsmaintenancetype.txt > prn"
            Close #a
            rep.txtfile = "c:\mmsmaintenancetype.txt"
            rep.Batfile = "c:\mmsmaintenancetype.bat"
            Screen.MousePointer = 0

End Sub

Private Sub Command2_Click()
Unload Me
End Sub



Private Sub DataCombo1_Click(Area As Integer)
Set Rs = New Recordset
Rs.Open "select distinct (b.description+' - '+ a.mn_type ) as dep from mm_pmjcdt a,MM_PMJCHD C,mm_mnttype b where A.JC_NO=C.JC_NO AND A.DIVCODE=C.DIVCODE AND C.DEPCODE BETWEEN '" & Mid$(DataCombo1.Text, 1, 2) & "' AND '" & Mid$(DataCombo2.Text, 1, 2) & "' AND  a.mn_type=b.mn_type ORDER BY DEP", DB, adOpenStatic
If Not Rs.EOF Then
    Set DataCombo3.RowSource = Rs
    DataCombo3.ListField = "dep"
    Set DataCombo4.RowSource = Rs
    DataCombo4.ListField = "dep"
    Rs.MoveFirst
    DataCombo3.Text = Rs(0)
    Rs.MoveLast
    DataCombo4.Text = Rs(0)
End If

End Sub

Private Sub DataCombo2_Click(Area As Integer)
Set Rs = New Recordset
Rs.Open "select distinct (b.description+' - '+ a.mn_type ) as dep from mm_pmjcdt a,MM_PMJCHD C,mm_mnttype b where A.JC_NO=C.JC_NO AND A.DIVCODE=C.DIVCODE AND C.DEPCODE BETWEEN '" & Mid$(DataCombo1.Text, 1, 2) & "' AND '" & Mid$(DataCombo2.Text, 1, 2) & "' AND  a.mn_type=b.mn_type ORDER BY DEP", DB, adOpenStatic
If Not Rs.EOF Then
    Set DataCombo3.RowSource = Rs
    DataCombo3.ListField = "dep"
    Set DataCombo4.RowSource = Rs
    DataCombo4.ListField = "dep"
    Rs.MoveFirst
    DataCombo3.Text = Rs(0)
    Rs.MoveLast
    DataCombo4.Text = Rs(0)
End If

End Sub

Private Sub DTPicker1_CloseUp(Index As Integer)
If Index = 0 Then MaskEdBox1(0).Text = DTPicker1(0).value
If Index = 1 Then MaskEdBox1(1).Text = DTPicker1(1).value
End Sub


Private Sub Form_Load()
Set DB = New Connection
DB.Open connectstring
Set Rs = New Recordset
Rs.Open "select distinct (a.depcode +' - '+b.depname ) as dep from mm_pmjchd a,in_dep b where a.depcode=b.depcode ", DB, adOpenStatic
If Not Rs.EOF Then
    Set DataCombo1.RowSource = Rs
    DataCombo1.ListField = "dep"
    Set DataCombo2.RowSource = Rs
    DataCombo2.ListField = "dep"
    Rs.MoveFirst
    DataCombo1.Text = Rs(0)
    Rs.MoveLast
    DataCombo2.Text = Rs(0)
End If
Set Rs = New Recordset
Rs.Open "select distinct (b.description+' - '+ a.mn_type ) as dep from mm_pmjcdt a,mm_mnttype b where a.mn_type=b.mn_type", DB, adOpenStatic
If Not Rs.EOF Then
    Set DataCombo3.RowSource = Rs
    DataCombo3.ListField = "dep"
    Set DataCombo4.RowSource = Rs
    DataCombo4.ListField = "dep"
    Rs.MoveFirst
    DataCombo3.Text = Rs(0)
    Rs.MoveLast
    DataCombo4.Text = Rs(0)
End If
MaskEdBox1(0).Text = Format(yfdate, "dd/mm/yyyy")
MaskEdBox1(1).Text = Format(yldate, "dd/mm/yyyy")
DTPicker1(0).value = pdate
DTPicker1(1).value = pdate
DTPicker1(0).MinDate = yfdate
DTPicker1(1).MaxDate = pdate
End Sub
Private Sub PRNHEAD()
Print #a, Chr(18)
Print #a, Space(5); CENTRE(divname, 80, " ")
Print #a, Space(5); "Maintenence wise Register "; Space(25) & " Dt : " & pdate & Space(2); "Pg .: " & Padl(Pg, 3, " ")
Print #a, Space(5); String(80, "-")
If Option1.value = True Then
    Print #a, Space(5); "SCH.NO   SCH.DT    MACNO  DESCRIPTION         FINISHEDDT  STATUS    REMARK   "
Else
    Print #a, Space(5); "SCH.NO   SCH.DT    MACNO  DESCRIPTION         CLOSE DATE  STATUS    REMARK   "
End If
Print #a, Space(5); String(80, "-")
Count1 = 5
End Sub
