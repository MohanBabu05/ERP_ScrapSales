VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form salrpt 
   Caption         =   "Sales Day Book"
   ClientHeight    =   8625
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10770
   LinkTopic       =   "Form4"
   MDIChild        =   -1  'True
   ScaleHeight     =   11055
   ScaleWidth      =   20370
   WindowState     =   2  'Maximized
   Begin VB.OptionButton Option3 
      Caption         =   "Cancelled Invoice"
      Height          =   195
      Left            =   6600
      TabIndex        =   17
      Top             =   5400
      Width           =   1695
   End
   Begin VB.OptionButton Option2 
      Caption         =   "Active Invoice"
      Height          =   195
      Left            =   4800
      TabIndex        =   16
      Top             =   5400
      Width           =   1455
   End
   Begin VB.OptionButton Option1 
      Caption         =   "All"
      Height          =   195
      Left            =   3480
      TabIndex        =   15
      Top             =   5400
      Width           =   855
   End
   Begin VB.CommandButton cmd_excel 
      Caption         =   "&Excel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5640
      TabIndex        =   14
      Top             =   5955
      Width           =   1215
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   810
      Top             =   1950
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Crystal"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4185
      TabIndex        =   13
      Top             =   5955
      Width           =   1215
   End
   Begin MSDataListLib.DataCombo DataCombo2 
      Height          =   315
      Left            =   5130
      TabIndex        =   12
      Top             =   4770
      Width           =   3765
      _ExtentX        =   6641
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Height          =   315
      Left            =   5130
      TabIndex        =   11
      Top             =   4320
      Width           =   3765
      _ExtentX        =   6641
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   5130
      TabIndex        =   7
      Top             =   2640
      Width           =   2085
   End
   Begin Crystal.CrystalReport CR1 
      Left            =   240
      Top             =   6480
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowSearchBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7125
      TabIndex        =   3
      Top             =   5955
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Report"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2655
      TabIndex        =   2
      Top             =   5955
      Width           =   1215
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   5130
      TabIndex        =   0
      Top             =   3195
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   661
      _Version        =   393216
      Format          =   221446145
      CurrentDate     =   39283
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   375
      Left            =   5130
      TabIndex        =   1
      Top             =   3795
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   661
      _Version        =   393216
      Format          =   221446145
      CurrentDate     =   39283
   End
   Begin VB.Label Label6 
      Caption         =   "To Party"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2925
      TabIndex        =   10
      Top             =   4800
      Width           =   1935
   End
   Begin VB.Label Label5 
      Caption         =   "From Party"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2925
      TabIndex        =   9
      Top             =   4290
      Width           =   1965
   End
   Begin VB.Label Label4 
      Caption         =   "Invoice Type"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2925
      TabIndex        =   8
      Top             =   2625
      Width           =   1860
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "Sales Day Book"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   2145
      TabIndex        =   6
      Top             =   1800
      Width           =   6840
   End
   Begin VB.Shape Shape1 
      Height          =   4785
      Left            =   2130
      Top             =   1800
      Width           =   6855
   End
   Begin VB.Label Label2 
      Caption         =   "To Date"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2925
      TabIndex        =   5
      Top             =   3795
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "From Date"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2925
      TabIndex        =   4
      Top             =   3195
      Width           =   1815
   End
End
Attribute VB_Name = "salrpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DB As Connection
Dim lincnt As Integer
Dim Rs As Recordset, rs1 As Recordset, RS2 As Recordset
Dim a As Integer
Dim pg As Integer
Dim cnt As Integer
Dim rsb As Recordset
'Dim XLSheet As Excel.Worksheet
'Dim XLBook As Excel.Workbook
'Dim Myxl As Excel.Application

Dim oExcel 'As Excel.Application
Dim oWorkbook 'As Excel.Workbook
Dim osheet 'As Excel.Worksheet

Private Sub cmd_excel_Click()
Dim CustCode As Variant
Dim custname As Variant
Dim custname1 As Variant
Dim ContNo As Variant
Dim sortname As Variant
Dim rate As Variant
Dim DelQty As Variant
Dim DesQty As Variant
Dim BalQty As Variant
Dim rs1 As New Recordset
CustCode = "": custname = "": ContNo = "": sortname = ""
    'If Val(Myxl.Application.Version) >= 8 Then
        'Set XLSheet = Myxl.ActiveSheet
    'Else
      '  Set XLSheet = Myxl
    'End If
        
    
        tmpfile = "Ageing_Report"
        tmppath1 = "d:\kalsofte\data\" & tmpfile & ".xls"
        
        Set oExcel = CreateObject("Excel.Application")
        Set oBook = oExcel.Workbooks.Add
    
        Set XLSheet = oBook.Worksheets(1)
        oExcel.Visible = True
    
        Dim FSort As String
        Dim TSort As String

        fd = Format(DTPicker1.value, "yyyy-mm-dd")
        td = Format(DTPicker2.value, "yyyy-mm-dd")
        
         actcaninv = ""
        If Option1.value = True Then
            actcaninv = "A"
        ElseIf Option2.value = True Then
            actcaninv = "N"
        ElseIf Option3.value = True Then
            actcaninv = "Y"
        End If
        
       
        XLSheet.Range("A8").ColumnWidth = 10
        XLSheet.Range("B8").ColumnWidth = 10.5
        XLSheet.Range("C8").ColumnWidth = 15.5
        XLSheet.Range("D8").ColumnWidth = 50.5
        XLSheet.Range("E8").ColumnWidth = 20.5
        XLSheet.Range("F8").ColumnWidth = 40
        XLSheet.Range("G8").ColumnWidth = 18
        XLSheet.Range("H8").ColumnWidth = 10
        XLSheet.Range("I8").ColumnWidth = 15
        XLSheet.Range("J8").ColumnWidth = 15
        XLSheet.Range("K8").ColumnWidth = 15
        XLSheet.Range("L8").ColumnWidth = 15
        XLSheet.Range("M8").ColumnWidth = 15
        XLSheet.Range("N8").ColumnWidth = 15
        XLSheet.Range("O8").ColumnWidth = 15
        XLSheet.Range("P8").ColumnWidth = 15
        
        Set Rs = New Recordset
        Rs.Open "SELECT div_printname,DIV_UNITNAME FROM PP_DIVMAS WHERE DIVCODE='" & divcode & "'", DB
       
        XLSheet.Cells(1, 5).value = Rs(0)
        XLSheet.Range("A1", "L1").MergeCells = True
        With XLSheet.Range("A1").Font
            .Bold = True
            .Size = 12
            .Color = vbBlue
        End With
        
        'XLSheet.Cells(2, 5).value = " Rs(1)"
        XLSheet.Range("A2", "L2").MergeCells = True
        With XLSheet.Range("A2").Font
            .Bold = True
            .Size = 9
            .Color = vbBlue
        End With
        
        XLSheet.Range("D:D").NumberFormat = "dd/mm/yyyy"


        If actcaninv = "A" Then
           XLSheet.Cells(7, 5).value = "Sales Day Book Custimized Report FROM " & Format(DTPicker1.value, "DD/MM/YY") & " TO " & Format(DTPicker2.value, "DD/MM/YY")
        ElseIf actcaninv = "N" Then
           XLSheet.Cells(7, 5).value = "Active Invoice Sales Day Book Custimized Report FROM " & Format(DTPicker1.value, "DD/MM/YY") & " TO " & Format(DTPicker2.value, "DD/MM/YY")
        ElseIf actcaninv = "Y" Then
           XLSheet.Cells(7, 5).value = "Cancelled Invoice Sales Day Book Custimized Report FROM " & Format(DTPicker1.value, "DD/MM/YY") & " TO " & Format(DTPicker2.value, "DD/MM/YY")
        End If

        XLSheet.Range("A7", "L7").MergeCells = True
        With XLSheet.Range("A7", "L7").Font
            .Bold = True
            .Size = 9
            .Color = vbBlue
        End With
        
        
        U = Format(DTPicker1.value, "yyyy/mm/dd")
        V = Format(DTPicker2.value, "yyyy/mm/dd")
        W = Trim(Mid(DataCombo1.Text, 1, InStr(DataCombo1.Text, "-") - 1))
        z = Trim(Mid(DataCombo2.Text, 1, InStr(DataCombo1.Text, "-") - 1))
        
        
        DB.Execute "Exec KSP_salesdaybook_customized '" & Trim(divcode) & "','" & Format(U, "YYYY-MM-DD") & "','" & Format(V, "YYYY-MM-DD") & "','" & W & "','" & z & "','" & Combo1.Text & "','" & actcaninv & "' "
        XLSheet.Cells(8, 1).value = "  S.No"
        XLSheet.Cells(8, 2).value = "  Inv No."
        XLSheet.Cells(8, 3).value = "  Inv. Date"
            
        XLSheet.Cells(8, 4).value = "  Party Name "
        XLSheet.Cells(8, 5).value = "  GST No"
        XLSheet.Cells(8, 6).value = "  Product "
        XLSheet.Cells(8, 7).value = "  Quantity (In KG's)"
        XLSheet.Cells(8, 8).value = "  Rate"
        XLSheet.Cells(8, 9).value = "  Materials Value  "
        XLSheet.Cells(8, 10).value = "  TCS "
        XLSheet.Cells(8, 11).value = "  CGST Amount"
        XLSheet.Cells(8, 12).value = "  SGST Amount"
        XLSheet.Cells(8, 13).value = "  IGST Amount"
        XLSheet.Cells(8, 14).value = "  ROFF"
        XLSheet.Cells(8, 15).value = "  Net Bill Amount"
        
        m_ROW = XLSheet.UsedRange.Rows.count
                lr = "A" & m_ROW
                HR = "S" & m_ROW
                With XLSheet.Range(lr, HR).Font
                    .Bold = True
                    .Size = 11
                    .Color = vbBlue
                End With
                m = XLSheet.UsedRange.Rows.count
                Max = m + 1
        
         Set rs1 = New Recordset
         rs1.Open "select inv_no,invdt,cust,gstinno,tcs_amt,totalamt FROM SS_Temp_SalesDaybookCustomized ", DB, adOpenStatic, adLockPessimistic
         
         If rs1.RecordCount > 0 Then
                m_ROW = XLSheet.UsedRange.Rows.count
                lr = "A" & m_ROW
                HR = "S" & m_ROW
                m = XLSheet.UsedRange.Rows.count
                
                Max = m + 1
                Set Rs = New Recordset
                Rs.Open "select  *FROM SS_Temp_SalesDaybookCustomized  Order By  inv_type, inv_no, invdt,  party_code ", DB, adOpenStatic, adLockPessimistic
                
                m = XLSheet.UsedRange.Rows.count
                Max = m + 1
                invnumber = ""
                rownum = 0
                For I = 0 To Rs.RecordCount - 1
                    m_ROW = XLSheet.UsedRange.Rows.count
                        rownum = I + 1
                        XLSheet.Cells(Max, 1) = I + 1
                        XLSheet.Cells(Max, 2) = Trim(Rs.Fields("inv_no"))
                        XLSheet.Cells(Max, 3).NumberFormat = "dd-mmm-yyyy"
                        XLSheet.Cells(Max, 3) = Format((Rs.Fields("invdt")), "dd-mmm-yyyy")
                        XLSheet.Cells(Max, 4) = Trim(Rs.Fields("cust"))
                        XLSheet.Cells(Max, 5) = Trim(Rs.Fields("gstinno"))
                        XLSheet.Cells(Max, 6) = Rs.Fields("product")
                        XLSheet.Cells(Max, 7) = Rs.Fields("kgs")
                        XLSheet.Cells(Max, 8) = Rs.Fields("rate_ex")
                        
                        XLSheet.Cells(Max, 9) = Val(Rs.Fields("matl_value"))
                        tot_matval = tot_matval + Val(Rs.Fields("matl_value"))
                        
                        XLSheet.Cells(Max, 10) = Val(Rs.Fields("tcs_amt"))
                        tot_tcsamount = tot_tcsamount + Val(Rs.Fields("tcs_amt"))
                        
                        XLSheet.Cells(Max, 11) = Val(Rs.Fields("cgstamt"))
                        tot_cgstamt = tot_cgstamt + Val(Rs.Fields("cgstamt"))
                        
                        XLSheet.Cells(Max, 12) = Val(Rs.Fields("sgstamt"))
                        tot_sgstamt = tot_sgstamt + Val(Rs.Fields("sgstamt"))
                        
                        XLSheet.Cells(Max, 13) = Val(Rs.Fields("igstamt"))
                        tot_igstamt = tot_igstamt + Val(Rs.Fields("igstamt"))
                        
                        XLSheet.Cells(Max, 14) = Val(Rs.Fields("rnd_off"))
                        tot_rndoff = tot_rndoff + Val(Rs.Fields("rnd_off"))
                        
                        XLSheet.Cells(Max, 15) = Val(Rs.Fields("totalamt"))
                        tot_toalamt = tot_toalamt + Val(Rs.Fields("totalamt"))
                        
                        Grand_tot_matval = Grand_tot_matval + Val(Rs.Fields("matl_value"))
                        Grand_tot_tcsamount = Grand_tot_tcsamount + Val(Rs.Fields("tcs_amt"))
                        Grand_tot_cgstamt = Grand_tot_cgstamt + Val(Rs.Fields("cgstamt"))
                        Grand_tot_sgstamt = Grand_tot_sgstamt + Val(Rs.Fields("sgstamt"))
                        Grand_tot_igstamt = Grand_tot_igstamt + Val(Rs.Fields("igstamt"))
                        Grand_tot_rndoff = Grand_tot_rndoff + Val(Rs.Fields("rnd_off"))
                        Grand_tot_toalamt = Grand_tot_toalamt + Val(Rs.Fields("totalamt"))
                       
                    Rs.MoveNext
                        If Rs.EOF = False Then
                         If (invnumber <> Trim(Rs.Fields("inv_no"))) And (rownum <> 1) Then
                                m_ROW = Max + 1
                                lr = "A" & m_ROW
                                HR = "S" & m_ROW
                                    With XLSheet.Range(lr, HR).Font
                                        .Bold = True
                                        .Size = 11
                                        .Color = vbRed
                                    End With
                                    
                                XLSheet.Cells(m_ROW, 7) = "T O T A L"
                                XLSheet.Cells(m_ROW, 9) = tot_matval
                                XLSheet.Cells(m_ROW, 10) = tot_tcsamount
                                XLSheet.Cells(m_ROW, 11) = tot_cgstamt
                                XLSheet.Cells(m_ROW, 12) = tot_sgstamt
                                XLSheet.Cells(m_ROW, 13) = tot_igstamt
                                XLSheet.Cells(m_ROW, 14) = tot_rndoff
                                XLSheet.Cells(m_ROW, 15) = tot_toalamt
                                
                                Max = Max + 2
                                
                                tot_matval = 0
                                tot_tcsamount = 0
                                tot_cgstamt = 0
                                tot_sgstamt = 0
                                tot_igstamt = 0
                                tot_rndoff = 0
                                tot_toalamt = 0
                            End If
                                invnumber = Trim(Rs.Fields("inv_no"))
                        Else
                            m_ROW = Max + 1
                                lr = "A" & m_ROW
                                HR = "S" & m_ROW
                                    With XLSheet.Range(lr, HR).Font
                                        .Bold = True
                                        .Size = 11
                                        .Color = vbRed
                                    End With
                                    
                                XLSheet.Cells(m_ROW, 7) = "T O T A L"
                                XLSheet.Cells(m_ROW, 9) = tot_matval
                                XLSheet.Cells(m_ROW, 10) = tot_tcsamount
                                XLSheet.Cells(m_ROW, 11) = tot_cgstamt
                                XLSheet.Cells(m_ROW, 12) = tot_sgstamt
                                XLSheet.Cells(m_ROW, 13) = tot_igstamt
                                XLSheet.Cells(m_ROW, 14) = tot_rndoff
                                XLSheet.Cells(m_ROW, 15) = tot_toalamt
                                
                                Max = Max + 2
                                
                                tot_matval = 0
                                tot_tcsamount = 0
                                tot_cgstamt = 0
                                tot_sgstamt = 0
                                tot_igstamt = 0
                                tot_rndoff = 0
                                tot_toalamt = 0
                        End If
                        
                        
                        
                    Max = Max + 1
                Next I
                Max = Max + 2
                
                m_ROW = XLSheet.UsedRange.Rows.count + 2
                lr = "A" & m_ROW
                HR = "S" & m_ROW
                    With XLSheet.Range(lr, HR).Font
                        .Bold = True
                        .Size = 13
                        .Color = vbRed
                    End With

                XLSheet.Cells(m_ROW, 7) = "G R A N D  T O T A L"
                XLSheet.Cells(m_ROW, 9) = Grand_tot_matval
                XLSheet.Cells(m_ROW, 10) = Grand_tot_tcsamount
                XLSheet.Cells(m_ROW, 11) = Grand_tot_cgstamt
                XLSheet.Cells(m_ROW, 12) = Grand_tot_sgstamt
                XLSheet.Cells(m_ROW, 13) = Grand_tot_igstamt
                XLSheet.Cells(m_ROW, 14) = Grand_tot_rndoff
                XLSheet.Cells(m_ROW, 15) = Grand_tot_toalamt
                
                Grand_tot_matval = 0
                Grand_tot_tcsamount = 0
                Grand_tot_cgstamt = 0
                Grand_tot_sgstamt = 0
                Grand_tot_igstamt = 0
                Grand_tot_rndoff = 0
                Grand_tot_toalamt = 0
                
End If
End Sub

Private Sub Command1_Click()
'DB.Execute "delete from scrptmp"
'DB.Execute "insert into scrptmp select a.divcode,a.invono,a.invdt,a.party_code,a.party_name,b.prod_desc,b.rate,b.qty,b.amount,b.st_amt,b.totalamt,b.it_amt from ig_winvhd a,ig_winvdt b where a.divcode='01' and a.invdt between '" & Format(DTPicker1.Value, "yyyy-mm-dd") & "' and '" & Format(DTPicker2.Value, "yyyy-mm-dd") & "'  and a.divcode=b.divcode and a.invono=b.invono order by a.invdt,a.invono"
'CR1.Connect = ConnectionString
''CR1.ReportFileName = App.Path & "\scrpsales.rpt"
'CR1.ReportFileName = Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "Report\Scrap\scrpsales.rpt"
'CR1.Formulas(0) = "sdate='" & Format(DTPicker1.Value, "dd/mm/yy") & "'"
'CR1.Formulas(1) = "edate='" & Format(DTPicker2.Value, "dd/mm/yy") & "'"
'CR1.WindowState = 2
'CR1.Action = 1
On Error GoTo Command1_Click_Error
    U = Format(DTPicker1.value, "yyyy/mm/dd")
    V = Format(DTPicker2.value, "yyyy/mm/dd")
    W = Trim(Mid(DataCombo1.Text, 1, InStr(DataCombo1.Text, "-") - 1))
    z = Trim(Mid(DataCombo2.Text, 1, InStr(DataCombo1.Text, "-") - 1))
    
    Y = ""
    X = Trim(Combo1.Text) '""
    s = ""
    actcaninv = ""
    If Option1.value = True Then
        actcaninv = "A"
    ElseIf Option2.value = True Then
        actcaninv = "N"
    ElseIf Option3.value = True Then
        actcaninv = "Y"
    End If
    
    
  Call SalesDayBook3wst(CStr(U), CStr(V), CStr(W), CStr(z), CStr(Y), CStr(X), CStr(s), CStr(actcaninv))
Exit Sub
Command1_Click_Error:
MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Command1_Click of Form wstrptform", vbInformation, head
End Sub
Public Sub SalesDayBook3wst(U As String, V As String, W As String, z As String, Y As String, X As String, s As String, actcaninv As String)

On Error GoTo SalesDayBook3wst_Error

Dim Dblvat As Double, Dblcst As Double, Taxablevalue As Double
Dim Rs As Recordset
Dim result As Recordset
Dim RPTV As Report.ReportView
Dim Cnn As Connection
Dim count As Integer
Dim jj, uu As Date
Dim invoiceno As String
Dim rx As Recordset
Dim Subkgs, Submatl_value, Subbed_amt, SubTaxablevalue, SubDblvat, SubDblcst, SubITamt, SubITSCamt, Subedu_cessamt, SubScAmt, Subrnd_off, Subtotalamt As Double
Dim Grkgs, Grmatl_value, Grbed_amt, GrTaxablevalue, GrDblvat, GrDblcst, GrITamt, GrITSCamt, Gredu_cessamt, GrScAmt, Grrnd_off, Grtotalamt As Double
         
Set Cnn = New Connection
Cnn.Open connectstring
    Set result = New Recordset
    If X = "All" Then
        result.Open "select distinct a.del_date,a.inv_type,A.PARTY_CODE from ig_winvhd a,ig_winvdt b where a.divcode=b.divcode and a.inv_type=b.inv_type and a.invono=b.invono and a.divcode='" & divcode & "' and a.del_date between '" & Format(U, "yyyy-mm-dd") & "'  and '" & Format(V, "yyyy-mm-dd") & "' AND PARTY_CODE BETWEEN '" & W & "' AND '" & z & "'  and  (isnull(a.cancelled,'N')= '" & actcaninv & "' or 'A'='" & actcaninv & "') order by a.del_date,a.inv_type  ", Cnn, adOpenStatic
    Else
        result.Open "select distinct a.del_date,a.inv_type,A.PARTY_CODE from ig_winvhd a,ig_winvdt b where a.divcode=b.divcode and a.inv_type=b.inv_type and a.invono=b.invono and a.divcode='" & divcode & "' and a.del_date between '" & Format(U, "yyyy-mm-dd") & "'  and '" & Format(V, "yyyy-mm-dd") & "' and a.inv_type='" & X & "' AND PARTY_CODE BETWEEN '" & W & "' AND '" & z & "'  and  (isnull(a.cancelled,'N')= '" & actcaninv & "' or 'A'='" & actcaninv & "') order by a.del_date,a.inv_type ", Cnn, adOpenStatic
    
    End If
    If result.RecordCount = 0 Then
        MsgBox "No Records Found", vbInformation, head
        Exit Sub
    End If
    count = 0
    Set RPTV = New Report.ReportView
    a = FreeFile
    Close #a
    Close
    'Open "C:\sss.TXT" For Output As #a
     Open KALFOLDERDATA & "\sss.TXT" For Output As #a
    pg = 1
    lincnt = 0
    
    Call SalesHeaderwst(CInt(pg), U, V, Y, CStr(div), CStr(X))
    
    Grkgs = 0: Grmatl_value = 0: Grbed_amt = 0: GrTaxablevalue = 0: GrDblvat = 0: GrDblcst = 0: GrITamt = 0: GrITSCamt = 0: Gredu_cessamt = 0: GrScAmt = 0: Grrnd_off = 0: Grtotalamt = 0
    
    While Not result.EOF
            count = count + 1
            jj = result("del_date")
            If uu <> result("del_date") Then
            uu = result("del_date")
            Print #a, Chr(27) + "E" + Space(3) + Padr(CStr(Format(result("del_date"), "dd/mm/yy")), 11, " ") + Chr(27) + "F"
            lincnt = lincnt + 1
            End If
          
          Set rx = New Recordset
          rx.Open "select a.inv_type ,convert(numeric,right(a.invono,6)) as inv_no,a.del_date,a.party_code,d.slname as Cust," & _
            " isnull(d.tinno,'') tinno,isnull(c.uom,'') unit,  c.scrdesc AS product,b.prod_code,b.RATE AS RATE_EX ," & _
            " isnull(b.amount,0) as matl_value, isnull(a.tax,0) as tax_amt, isnull(a.bed_amt,0) as bed_amt, " & _
            " ISNULL(a.edu_cessamt,0) edu_cessamt,isnull(a.TCS_amt,0) tcs_amt,isnull(a.itamt,0) as itamt, " & _
            " isnull(a.totalamt,0) as TOTALAMT,  isnull(a.itscamt,0) itscamt,isnull(a.sc_amt,0) " & _
            " scamt,isnull(a.roundoff,0) as rnd_off, sum(isnull(b.qty,0))  as kgs,taxtype=case when d.state_code=div.state_code " & _
            " then 'VAT' else 'CST' end  from ig_winvhd a INNER  join ig_winvdt b on a.divcode=b.divcode and a.inv_type=b.inv_type " & _
            " and a.invono=b.invono  inner join IG_scraptype c  on  b.divcode=c.divcode and b.prod_code=c.scrtyp left outer " & _
            " join fa_slmas d on a.party_code=d.slcode  left OUTER join pp_divmas div on div.divcode=a.divcode   where " & _
            " a.del_date='" & Format(result("del_date"), "yyyy-mm-dd") & "' and a.inv_type='" & result("inv_type") & "' AND A.PARTY_CODE = '" & result("Party_code") & "'   and  (isnull(a.cancelled,'N')= '" & actcaninv & "'or 'A'='" & actcaninv & "') Group By a.inv_type,a.invono " & _
            " ,a.del_date,a.party_code,d.slname ,c.scrdesc ,b.prod_code,b.RATE ,isnull(b.amount,0),  isnull(a.tax,0) " & _
            " , isnull(a.bed_amt,0) , ISNULL(a.edu_cessamt,0),isnull(a.TCS_amt,0),isnull(a.TOTALAMT,0) ,  isnull(a.itscamt,0), " & _
            " isnull(a.itamt,0),isnull(a.sc_amt,0), isnull(a.roundoff,0), d.state_code,div.state_code,isnull(d.tinno,''), " & _
            " isnull(c.uom,''),a.totalamt,a.matl_value,b.amount order by a.invono,d.slname,c.scrdesc", Cnn, adOpenStatic

       ' rx.Open " select a.inv_type ,convert(numeric,right(a.invono,6)) as inv_no,a.del_date,a.party_code,d.slname as Cust, " & _
                " isnull(d.tinno,'') tinno,isnull(c.uom,'') unit,  c.scrdesc AS product,b.prod_code,b.RATE AS RATE_EX , " & _
                " isnull(b.amount,0) as matl_value, isnull(b.st_amt,0) as tax_amt, isnull(b.bed_amt,0) as bed_amt, " & _
                " ISNULL(b.edu_cessamt,0) edu_cessamt,isnull(b.TCS_amt,0) tcs_amt,isnull(b.it_amt,0) as itamt,  round((isnull(a.totalamt,0)/a.matl_value *b.amount),2) TOTALAMT, " & _
                " isnull(b.itsc_amt,0) itscamt,isnull(b.sc_amt,0) scamt,isnull(a.roundoff,0) as rnd_off, sum(isnull(b.qty,0)) " & _
                " as kgs,taxtype=case when d.state_code=div.state_code then 'VAT' else 'CST' end  from ig_winvhd a INNER " & _
                " join ig_winvdt b on a.divcode=b.divcode and a.inv_type=b.inv_type and a.invono=b.invono  inner join IG_scraptype c " & _
                " on  b.divcode=c.divcode and b.prod_code=c.scrtyp left outer join fa_slmas d on a.party_code=d.slcode  left OUTER join pp_divmas div on div.divcode=a.divcode  " & _
                " where a.del_date='" & Format(result("del_date"), "yyyy-mm-dd") & "' and a.inv_type='" & result("inv_type") & "' AND A.PARTY_CODE = '" & result("Party_code") & "'" & _
                " Group By a.inv_type,a.invono ,a.del_date,a.party_code,d.slname ,c.scrdesc ,b.prod_code,b.RATE ,isnull(b.amount,0), " & _
                " isnull(b.st_amt,0) , isnull(b.bed_amt,0) , ISNULL(b.edu_cessamt,0),isnull(b.TCS_amt,0),isnull(b.TOTALAMT,0) , " & _
                " isnull(b.itsc_amt,0),isnull(b.it_amt,0),isnull(b.sc_amt,0), isnull(a.roundoff,0), d.state_code,div.state_code,isnull(d.tinno,'')," & _
                " isnull(c.uom,''),a.totalamt,a.matl_value,b.amount order by a.invono,d.slname,c.scrdesc", cnn, adOpenStatic

                        '" Group By a.inv_type,a.invono ,a.del_date,a.party_code,d.slname ,c.scrdesc ,b.prod_code,b.RATE ,isnull(a.matl_value,0), isnull(a.tax,0) , isnull(a.bed_amt,0) ," & _
                        '" ISNULL(a.edu_cessamt,0),isnull(a.TCS_amt,0),isnull(A.TOTALAMT,0) , isnull(a.itscamt,0),isnull(a.sc_amt,0), isnull(a.roundoff,0), d.state_code,div.state_code,isnull(d.tinno,''),isnull(c.uom,'') order by a.invono,d.slname,c.scrdesc", cnn, adOpenStatic
                 If lincnt >= 65 Then
                    Print #a, Space(3) + String(230, "-")
                    Print #a, Chr(12)
                    lincnt = 0
                    pg = pg + 1
                    Call SalesHeaderwst(CInt(pg), U, V, Y, CStr(div), CStr(X))
                 End If
        
        If rx.EOF = False Then
            Dim p As Integer
            p = 0
           While Not rx.EOF
                Dblvat = IIf(rx!taxtype = "VAT", rx!tax_Amt, 0)
                Dblcst = IIf(rx!taxtype <> "VAT", rx!tax_Amt, 0)
                Taxablevalue = rx!bed_amt + rx!matl_value
                If Trim(invoiceno) <> Trim(rx("inv_no")) Then
                invoiceno = rx("inv_no")
                Print #a, Space(3) + Padr(CStr(rx("inv_no")), 12, " ") + Space(1) + Padr(rx("cust"), 26, " ") + Space(1) + Padr(rx!TINNO, 11, " ") + Space(1);
                Print #a, Padr(rx!Product, 21, " ") + Space(1) + Padr(rx!UNIT, 8, " ") + Space(1) + Padl(INF(rx!Kgs, 3), 18, "") + Space(1) + Padl(INF(rx!rate_ex, 2), 9, " ") + Padl(INF(rx!matl_value, 2), 18, " ");
                Print #a, Space(1) + Padl(INF(rx!bed_amt, 2), 12, " ") + Padl(INF(Taxablevalue, 2), 15, " ") & Padl(INF(Dblvat, 2), 13, " ") + Padl(INF(Dblcst, 2), 13, " ") + Space(1) + Padl(INF(rx!Tcs_amt, 2), 12, " ") + Padl(INF(rx!ITamt, 2), 8, " ") + Space(1) + Padl(INF(rx!rnd_off, 2), 8, " ") + Space(1) + Padl(INF(Round(rx!TOTALAMT), 0), 16, " ")
                Subkgs = Subkgs + rx!Kgs: Submatl_value = Submatl_value + rx!matl_value: Subbed_amt = Subbed_amt + rx!bed_amt: SubTaxablevalue = SubTaxablevalue + Taxablevalue: SubDblvat = SubDblvat + Dblvat: SubDblcst = SubDblcst + Dblcst: SubITamt = SubITamt + rx!ITamt: Subtcsamt = Subtcsamt + rx!Tcs_amt: SubITSCamt = SubITSCamt + rx!ITSCamt: Subedu_cessamt = Subedu_cessamt + rx!edu_cessamt: SubScAmt = SubScAmt + rx!ScAmt: Subrnd_off = Subrnd_off + rx!rnd_off: Subtotalamt = Subtotalamt + Round(rx!TOTALAMT)
                Grkgs = Grkgs + rx!Kgs: Grmatl_value = Grmatl_value + rx!matl_value: Grbed_amt = Grbed_amt + rx!bed_amt: GrTaxablevalue = GrTaxablevalue + Taxablevalue: GrDblvat = GrDblvat + Dblvat: GrDblcst = GrDblcst + Dblcst: GrITamt = GrITamt + rx!ITamt: Grtcsamt = Grtcsamt + rx!Tcs_amt: GrITSCamt = GrITSCamt + rx!ITSCamt: Gredu_cessamt = Gredu_cessamt + rx!edu_cessamt: GrScAmt = GrScAmt + rx!ScAmt: Grrnd_off = Grrnd_off + rx!rnd_off: Grtotalamt = Grtotalamt + Round(rx!TOTALAMT)
                Else
                Print #a, Space(3) + Padr("", 12, " ") + Space(1) + Padr("", 26, " ") + Space(1) + Padr("", 11, " ") + Space(1);
                Print #a, Padr(rx!Product, 21, " ") + Space(1) + Padr(rx!UNIT, 8, " ") + Space(1) + Padl(INF(rx!Kgs, 3), 18, "") + Space(1) + Padl(INF(rx!rate_ex, 2), 9, " ") + Padl(INF(rx!matl_value, 2), 18, " ")
                Subkgs = Subkgs + rx!Kgs: Submatl_value = Submatl_value + rx!matl_value
                Grkgs = Grkgs + rx!Kgs: Grmatl_value = Grmatl_value + rx!matl_value
                End If
                p = p + 1
                lincnt = lincnt + 1
                rx.MoveNext
            Wend
        
                If lincnt + 3 > 65 Then
                    Print #a, Space(3) + String(230, "-")
                    Print #a, Chr(12)
                    lincnt = 0
                    pg = pg + 1
                    Call SalesHeaderwst(CInt(pg), U, V, Y, CStr(div), CStr(X))
                End If
        End If
        result.MoveNext
        If Not result.EOF Then
        Print #a,
        lincnt = lincnt + 1
        If jj <> result("del_date") Then
            If count > 1 Then
                count = 0
                Print #a, Space(3) + Space(73) + String(230 - 73, "-") & Chr(27) + "E"
                Print #a, Space(3) + Padr(" ", 12, " ") + Space(1) + Padr("", 26, " ") + Space(1) + Padr("", 11, " ") + Space(1);
                
                Print #a, Padr("Day Total", 21, " ") + Space(4) + Padr(" ", 5, " ") + Space(1) + Padl(INF(Subkgs, 3), 18, "") + Space(1) + Padl("", 9, " ") + Padl(INF(Submatl_value, 2), 18, " ") + Space(1) + Padl(INF(Subbed_amt, 2), 12, " ") + Padl(INF(SubTaxablevalue, 2), 15, " ");
                'Print #a, Padl(INF(Dblvat, 2), 12, " ") + Padl(INF(Dblcst, 2), 12, " ") + Space(1) + Padl(INF(SubITamt, 2), 9, " ") + Space(1) + Padl(INF(SubITSCamt, 2), 9, " ") + Space(1) + Padl(INF(Subedu_cessamt, 2), 9, " ") + Space(1) + Padl(INF(SubScAmt, 2), 9, " ") + Padl(INF(Subrnd_off, 2), 7, " ") + Space(1) + Padl(INF(Subtotalamt, 0), 18, " ") & Chr(27) + "F"
                Print #a, Padl(INF(SubDblvat, 2), 13, " ") + Padl(INF(SubDblcst, 2), 13, " ") + Space(1) + Padl(INF(Subtcsamt, 2), 12, " ") + Padl(INF(SubITamt, 2), 8, " ") + Space(1) + Padl(INF(Subrnd_off, 2), 8, " ") + Space(1) + Padl(INF(Subtotalamt, 0), 16, " ") & Chr(27) + "F"
                
                Print #a, Space(3) + Space(73) + String(230 - 73, "-")
                lincnt = lincnt + 3
                Subkgs = 0: Submatl_value = 0: Subbed_amt = 0: SubTaxablevalue = 0: SubDblvat = 0: SubDblcst = 0: SubITamt = 0: Subtcsamt = 0: SubITSCamt = 0: Subedu_cessamt = 0: SubScAmt = 0: Subrnd_off = 0: Subtotalamt = 0
            End If
        End If
        End If
Wend
       
       If lincnt + 3 > 65 Then
                Print #a, Space(3) + String(230, "-")
                Print #a, Chr(12)
                lincnt = 0
                pg = pg + 1
                Call SalesHeaderwst(CInt(pg), U, V, Y, CStr(div), CStr(X))
       End If
                Print #a, Space(3) + Space(73) + String(230 - 73, "-") & Chr(27) + "E"
                Print #a, Space(3) + Padr(" ", 12, " ") + Space(1) + Padr("", 26, " ") + Space(1) + Padr("", 11, " ") + Space(1);
                
                Print #a, Padr("Day Total", 21, " ") + Space(4) + Padr(" ", 5, " ") + Space(1) + Padl(INF(Subkgs, 3), 18, "") + Space(1) + Padl("", 9, " ") + Padl(INF(Submatl_value, 2), 18, " ") + Space(1) + Padl(INF(Subbed_amt, 2), 12, " ") + Padl(INF(SubTaxablevalue, 2), 15, " ");
                'Print #a, Padl(INF(Dblvat, 2), 12, " ") + Padl(INF(Dblcst, 2), 12, " ") + Space(1) + Padl(INF(SubITamt, 2), 9, " ") + Space(1) + Padl(INF(SubITSCamt, 2), 9, " ") + Space(1) + Padl(INF(Subedu_cessamt, 2), 9, " ") + Space(1) + Padl(INF(SubScAmt, 2), 9, " ") + Padl(INF(Subrnd_off, 2), 7, " ") + Space(1) + Padl(INF(Subtotalamt, 0), 18, " ") & Chr(27) + "F"
                Print #a, Padl(INF(SubDblvat, 2), 13, " ") + Padl(INF(SubDblcst, 2), 13, " ") + Space(1) + Padl(INF(Subtcsamt, 2), 12, " ") + Padl(INF(SubITamt, 2), 8, " ") + Space(1) + Padl(INF(Subrnd_off, 2), 8, " ") + Space(1) + Padl(INF(Subtotalamt, 0), 16, " ") & Chr(27) + "F"
                
                Print #a, Space(3) + Space(73) + String(230 - 73, "-")
                lincnt = lincnt + 3
                
                Print #a, Space(3) + String(230, "-") & Chr(27) + "E"
                Print #a, Space(3) + Padr(" ", 12, " ") + Space(1) + Padr("", 26, " ") + Space(1) + Padr("", 11, " ") + Space(1);
                
                Print #a, Padr("Grand Total", 21, " ") + Space(1) + Padr(" ", 8, " ") + Space(1) + Padl(INF(Grkgs, 3), 18, "") + Space(1) + Padl("", 9, " ") + Padl(INF(Grmatl_value, 2), 18, " ") + Space(1) + Padl("", 12, " ") + Padl(INF(GrTaxablevalue, 2), 15, " ");
                Print #a, Padl("", 13, " ") + Padl(INF(GrDblcst, 2), 13, " ") + Space(1) + Padl("", 12, " ") + Padl(INF(GrITamt, 2), 8, " ") + Space(1) + Padl("", 8, " ") + Space(1) + Padl(INF(Grtotalamt, 0), 16, " ") & Chr(27) + "F"
                
                Print #a, Space(3) + Padr(" ", 12, " ") + Space(1) + Padr("", 26, " ") + Space(1) + Padr("", 11, " ") + Space(1);
                Print #a, Padr("           ", 21, " ") + Space(1) + Padr(" ", 8, " ") + Space(1) + Padl("", 18, "") + Space(1) + Padl("", 9, " ") + Padl("", 18, " ") + Space(1) + Padl(INF(Grbed_amt, 2), 12, " ") + Padl("", 15, " ");
                Print #a, Padl(INF(GrDblvat, 2), 13, " ") + Padl("", 13, " ") + Space(1) + Padl(INF(Grtcsamt, 2), 12, " ") + Padl("", 8, " ") + Space(1) + Padl(INF(Grrnd_off, 2), 8, " ") + Space(1) + Padl("", 16, " ") & Chr(27) + "F"
                
                'Print #a, Padl(INF(Dblvat, 2), 12, " ") + Padl(INF(Dblcst, 2), 12, " ") + Space(1) + Padl(INF(GrITamt, 2), 9, " ") + Space(1) + Padl(INF(GrITSCamt, 2), 9, " ") + Space(1) + Padl(INF(Gredu_cessamt, 2), 9, " ") + Space(1) + Padl(INF(GrScAmt, 2), 9, " ") + Padl(INF(Grrnd_off, 2), 7, " ") + Space(1) + Padl(INF(Grtotalamt, 0), 18, " ") & Chr(27) + "F"
                Print #a, Space(3) + String(230, "-")
                lincnt = lincnt + 4

Print #a, Chr(12)
Print #a, Chr(18)
Close #a
'a = FreeFile
'Open "c:\sss.bat" For Output As #a
'Print #a, "cd\"
'Print #a, "c:"
'Print #a, "cd\"
'Print #a, "type sss.txt>prn"
'Close #a
'RPTV.txtfile = "c:\sss.txt"
'RPTV.Batfile = "c:\sss.bat"
a = FreeFile
Call KALBATPROCESS("sss")

Exit Sub

SalesDayBook3wst_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Command1_Click of Form wstrptform", vbInformation, head
End Sub

Public Sub SalesHeaderwst(pg1 As Integer, U As String, V As String, Y As String, s As String, X As String)

On Error GoTo SalesHeaderwst_Error
    
    Print #a, Chr(18)
    Print #a, Space(3) + Chr(27) & "E" + Space(5) + CENTRE(Trim(divname), 132, " ") + Chr(27) & "F"
    Print #a,
    
    Set rsb = New Recordset
    rsb.Open "SELECT DESCRIPTION FROM IG_INVTYPE WHERE INV_TYPE ='" & X & "'", DB, adOpenStatic

    If rsb.RecordCount > 0 Then
        INVTYPE1 = " - " & rsb(0)
    Else
        INVTYPE1 = " "
    End If
       
    SR = Format(pdate, "DD/MM/YY") + Space(2)

    Print #a, Space(3) + Chr(27) & "E" & Padr("Scrap Sales Day Book From " & Format(U, "dd/mm/yy") & Space(1) & " To " & Space(1) & Format(V, "dd/mm/yy"), 132 - 82, " ") & Space(2) & CENTRE("Option : Datewise-" & X, 39, " ") & Chr(27) & "F" + Space(1) & Padl("Dt: " & Format(pdate, "dd/mm/yy") & " Pg.: " + CStr(pg1), 40, " ") & Chr(15)

    Print #a, Space(3) + String(230, "-") + Chr(27) & "E" '27
    
    Print #a, Space(3) + Padr("Date", 10, " ")
    Print #a, Space(3) + Padr("Inv No.", 12, " ") + Space(1) + Padr("Customer", 26, " ") + Space(1) + Padr("TIN No", 11, " ") + Space(1);
    Print #a, Padr("Product Name", 21, " ") + Space(1) + Padr("Unit", 8, " ") + Space(1) + Padl("Wt. in KGS", 18, "") + Space(1) + Padl("Rate", 9, " ") + Padl("Assessable Value", 18, " ") + Space(1) + Padl("Excise", 12, " ") + Padl("Taxable Value", 15, " ");
    'Print #a, Padl("VAT", 12, " ") + Padl("CST", 12, " ") + Space(1) + Padl("IT TCS", 9, " ") + Space(1) + Padl("IT SC", 9, " ") + Space(1) + Padl("Edu.Cess", 9, " ") + Space(1) + Padl("SC Amt.", 8, " ") + Space(1) + Padl("Rnd off", 7, " ") + Space(1) + Padl("Total Amount", 18, " ") + Chr(27) & "F"
    Print #a, Padl("VAT", 13, " ") + Padl("CST", 13, " ") + Space(1) + Padl("   TCS", 12, " ") + Padl("IT", 8, "") + Space(1) + Padl("Rnd off ", 8, " ") + Space(1) + Padl("Total Amount ", 16, " ") & Chr(27) & "F"
    Print #a, Space(3) + String(230, "-")
    lincnt = lincnt + 8
Exit Sub
SalesHeaderwst_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure SalesHeaderwst of Form wstrptform", vbInformation, head
End Sub
Public Sub countAbstract_daywisewst(U As String, V As String, W As String, z As String, Y As String, X As String, s As String, pg1 As Integer, lincnt As Integer)
Dim rs1 As Recordset
Dim result As Recordset
Dim SR As String
Dim pg, co As Integer
Dim INV, packs, nettkgs, value, valuetax, oth, cess, hsc, edu, tcs, Bed, rate, char, fw As Double
On Error GoTo countAbstract_daywisewst_Error
INV = 0
Dim tot, tot1, tot2, tot3, tot4 As Double
Dim g As String
Dim Cnn As Connection
Set Cnn = New Connection
Cnn.Open connectstring
div = s
Set rs1 = New Recordset
Set result = New Recordset
If div = "A " Then
  rs1.Open " Select  H.product_code,H.description,H.pack_type,h.cust_code,sum(H.matl_value)AS MATL_VALUE,sum(H.cess_amt)AS CESS_AMT,sum(H.bed_amt) AS BED_AMT,sum(H.aed_amt) AS AED_AMT,sum(H.tax_amt)AS TAX_AMT,SUM(H.ins_amt)AS INS_AMT,sum(H.lsc_amt) AS LSC_AMT,sum(H.nett_kgs) AS NETT_KGS, " & _
            " SUM(H.rnd_off) AS RND_OFF,SUM(H.freight) AS FREIGHT,SUM(H.CHARITY) AS CHARITY,SUM(H.TOTAL_AMT) AS TOTALAMT ,sum (h.PACKS) AS PACKS From(select  a.inv_no,b.product_code,c.SHORT_CODE AS description,g.description as pack_type,sum(b.value) as matl_value,sum(b.cess_amt) as cess_amt," & _
            " sum(b.bed_amt) as bed_amt,sum(b.aed_amt) as aed_amt,sum(b.tax_amt) as tax_amt, (a.ins_amt) as ins_amt,sum(b.lsc_amt) as lsc_amt,sum(b.nett_kgs) as nett_kgs, " & _
            " (rnd_off) as rnd_off,(A.CHARITY) AS CHARITY,(a.freight) as freight,(A.TOTAL_AMT) as total_amt, sum(B.PACKS) As PACKS from ig_rinvhd a,ig_rinvdt b  ,IG_RPRODUCT c ,fa_slmas e , " & _
            " fa_slmas d,ig_packtype g Where g.pack_type = c.pack_type  and a.Date Between '" & Format(U, "yyyy-mm-dd") & "'  and '" & Format(V, "yyyy-mm-dd") & "'  " & _
            " AND a.cust_code Between '" & W & "' and '" & z & "'  and  a.divcode=b.divcode and a.inv_type=b.inv_type and a.inv_no=b.inv_no and a.cust_code=d.slcode and b.divcode=c.divcode   and b.product_code=c.product_code and a.brok_code*=e.slcode and a.inv_type='" & X & "' " & _
            " group by a.inv_no,b.product_code,c.SHORT_CODE,h.cust_code,g.description,a.TOTAL_AMT , a.Charity, a.INS_AMT, a.FREIGHT, a.RND_OFF,a.hscess_amt,a.educess_amt,a.tcs_amt ) H GROUP BY H.product_code,H.description,H.pack_type,h.hscess_amt,h.educess_amt,h.tcs_amt ", Cnn, adOpenStatic
Else
   rs1.Open " Select  H.product_code,H.description,H.pack_type,sum(isnull(H.matl_value,0))AS MATL_VALUE,sum(H.cess_amt)AS CESS_AMT,sum(H.bed_amt) AS BED_AMT,sum(H.aed_amt) AS AED_AMT,sum(H.tax_amt)AS TAX_AMT,SUM(H.ins_amt)AS INS_AMT,sum(H.lsc_amt) AS LSC_AMT,sum(H.nett_kgs) AS NETT_KGS, " & _
            " SUM(H.rnd_off) AS RND_OFF,SUM(H.freight) AS FREIGHT,SUM(H.CHARITY) AS CHARITY,SUM(H.TOTAL_AMT) AS TOTALAMT ,sum (h.PACKS) AS PACKS,h.hscess_amt as hscess_amt,h.educess_amt as educess_amt,h.tcs_amt as tcs_amt,sum(h.rate_ex) as rateex From(select  a.inv_no,b.product_code,c.SHORT_CODE AS description,g.description as pack_type,sum(isnull(b.value,0)) as matl_value,sum(isnull(b.cess_amt,0)) as cess_amt," & _
            " sum(isnull(b.bed_amt,0)) as bed_amt,sum(isnull(b.aed_amt,0)) as aed_amt,sum(isnull(b.tax_amt,0)) as tax_amt, isnull(a.ins_amt,0) as ins_amt,sum(isnull(b.lsc_amt,0)) as lsc_amt,sum(isnull(b.nett_kgs,0)) as nett_kgs, " & _
            " (rnd_off) as rnd_off,sum(isnull(b.CHARITY,0)) AS CHARITY,sum(isnull(b.fwdchrg,0)) as freight,(A.TOTAL_AMT) as total_amt, sum(isnull(B.PACKS,0)) As PACKS,sum(isnull(b.hscess_amt,0)) as hscess_amt,sum(isnull(b.educess_amt,0)) as educess_amt,isnull(a.tcs_amt,0) as tcs_amt,sum(isnull(b.rate_ex,0)) as rate_ex from ig_rinvhd a,ig_rinvdt b  ,IG_RPRODUCT c ,fa_slmas e , " & _
            " fa_slmas d,ig_packtype g Where g.pack_type = c.pack_type  and a.Date Between '" & Format(U, "yyyy-mm-dd") & "'  and '" & Format(V, "yyyy-mm-dd") & "'   " & _
            " AND A.DIVCODE='" & div & "' and a.divcode=b.divcode and a.inv_type=b.inv_type and a.inv_no=b.inv_no and a.cust_code=d.slcode and b.divcode=c.divcode   and b.product_code=c.product_code and a.brok_code*=e.slcode and a.inv_type='" & X & "' " & _
            " group by a.inv_no,b.product_code,c.SHORT_CODE,g.description,a.TOTAL_AMT , b.Charity, a.INS_AMT, b.fwdchrg, a.RND_OFF,b.hscess_amt,b.educess_amt,a.tcs_amt ) H GROUP BY H.product_code,H.description,H.pack_type,h.hscess_amt,h.educess_amt,h.tcs_amt", Cnn, adOpenStatic
       
    'RS1.Open " Select  H.product_code,H.description,H.pack_type,h.cust_code,sum(H.matl_value)AS MATL_VALUE,sum(H.cess_amt)AS CESS_AMT,sum(H.bed_amt) AS BED_AMT,sum(H.aed_amt) AS AED_AMT,sum(h.hscess_amt) as hscess_amt,sum(h.educess_amt) as educess_amt,sum(h.tcs_amt) as tcs_amt,sum(H.tax_amt)AS TAX_AMT,SUM(H.ins_amt)AS INS_AMT,sum(H.lsc_amt) AS LSC_AMT,sum(H.nett_kgs) AS NETT_KGS, " & _
            " SUM(H.rnd_off) AS RND_OFF,SUM(H.freight) AS FREIGHT,SUM(H.CHARITY) AS CHARITY,SUM(H.TOTAL_AMT) AS TOTALAMT ,sum (h.PACKS) AS PACKS From(select  a.inv_no,b.product_code,c.SHORT_CODE AS description,g.description as pack_type,sum(b.value) as matl_value,sum(b.cess_amt) as cess_amt," & _
            " sum(b.bed_amt) as bed_amt,sum(b.aed_amt) as aed_amt,sum(b.tax_amt) as tax_amt, (a.ins_amt) as ins_amt,sum(b.lsc_amt) as lsc_amt,sum(b.nett_kgs) as nett_kgs, " & _
            " (rnd_off) as rnd_off,(A.CHARITY) AS CHARITY,(a.freight) as freight,(A.TOTAL_AMT) as total_amt, sum(B.PACKS) As PACKS from ig_rinvhd a,ig_rinvdt b  ,IG_RPRODUCT c ,fa_slmas e , " & _
            " fa_slmas d,ig_packtype g Where g.pack_type = c.pack_type  and a.Date Between '" & Format(u, "yyyy-mm-dd") & "'  and '" & Format(v, "yyyy-mm-dd") & "'   " & _
            " AND A.DIVCODE='" & div & "' and a.divcode=b.divcode and a.inv_type=b.inv_type and a.inv_no=b.inv_no and a.cust_code=d.slcode and b.divcode=c.divcode   and b.product_code=c.product_code and a.brok_code*=e.slcode and a.inv_type='" & x & "' " & _
            " group by a.inv_no,b.product_code,c.SHORT_CODE,h.cust_code,g.description,a.TOTAL_AMT , a.Charity, a.INS_AMT, a.FREIGHT, a.RND_OFF ) H GROUP BY H.product_code,H.description,H.pack_type ", cnn, adOpenStatic


End If
If rs1.EOF Then
   'MsgBox "No Records Found", vbInformation, head
   Exit Sub
End If
pg1 = pg1 + 1
rc = rs1.RecordCount
co = 0

If (lincnt + rs1.RecordCount + 8) <= pagelen Then
   Print #a,
   Print #a, Space(16) + Chr(27) + "E" + CENTRE(Trim("Abstract"), 202, " ") + Chr(27) + "F"
   lincnt = lincnt + 2
   Print #a, Space(5) + String(218, "-")
   'Print #a, Chr(27) + "E" + Space(16) + "Product Name" + Space(20) + "Unit" + Space(5) + Space(1) + "Packs" + Space(7) + "Net Wt.Kgs" + Space(10); "Ex-Mill" + Space(2) + "Charity" + Space(2) + " B.E.D" + Space(6) + " A.E.D" + Space(5) + "Cess" + Space(2) + "Taxable Value" + Space(6) + "Sales Tax" + Space(1) + "  Surcharge" + Space(1) + Space(2) + "Freight" + " Insurance" + Space(1) + " R-Off" + Space(5) + " Invoice Amt" + Chr(27) + "F"
   'Print #a, Chr(27) + "E" + Space(16) + Padr("Product Name", 23, " ") + Padr("Unit", 7, " ") + Padr("Packs", 6, " ") + Padl("in Kgs", 12, " ") + Padl("Rate", 11, " ") + Padl("Ex-Mill", 17, " ") + Padl("Excise", 10, " ") + Padl("Cess", 11, " ") + Padl("Educess", 11, " ") + Padl("HS.Cess", 11, " ") + Padl("TaxValue", 19, " ") + Padl("VAT", 13, " ") + Space(1) + Padl("CST", 11, " ") + Padl("TCS", 11, " ") + Padl("Others", 11, " ") + Padl("Invoice Amt", 17, " ") + Chr(27) + "F"  'Padl(" ", 8, " ")
   Print #a, Space(5) + Padr("Product Name", 23, " ") + Padr("Unit", 7, " ") + Padr("Packs", 6, " ") + Padl("in Kgs", 12, " ") + Padl("Rate", 11, " ") + Padl("Ex-Mill", 17, " ") + Padl("Excise", 10, " ") + Padl("EduCess", 11, " ") + Padl("HS.cess", 11, " ") + Space(1) + Padl("ForWarding", 11, " ") + Padl("Charity", 13, " ") + Padl("Value", 19, " ") + Space(1) + Padl("VAT", 11, " ") + Padl("CST", 11, " ") + Padl("M.Cess", 11, " ") + Padl("TCS", 8, " ") + Padl("Others", 7, " ") + Padl("Invoice Amt", 17, " ")
   Print #a, Space(5) + String(218, "-")
   lincnt = lincnt + 3
Else
   ''pg1 = pg1 + 1
   Print #a, Chr(12)
   Print #a, Chr(18) + Space(5) + Chr(27) + "E" + CENTRE(Trim(divname), 130, " ") + Chr(27) + "F" & Chr(15)
   Print #a, Space(16) + Chr(27) + "E" + CENTRE(Trim("Abstract"), 200, " ") + Chr(27) + "F"
   ''Print #a, Space(16) + "Sales Book Register from" & Space(1) & Format(u, "dd/mm/yy") & Space(1) & "to" & Space(1) & Format(v, "dd/mm/yy  ") '& Padl(SR, 45, " ")
   SR = Format(CStr(pdate), "dd/mm/yy") + Space(2)
   Print #a, Space(16) + "Sales Book Register from" & Space(1) & Format(z, "dd/mm/yy") & Space(1) & "to" & Space(1) & Format(U, "dd/mm/yy") + Space(44) + "        " & Padl(Format(SR, "DD/MM/YY"), 90 + 9, " ") + Space(1); "PG. :" + Padl(pg1, 3, " ")
   'Print #a, Space(16) + Padr(Chr(27) & "E" & Y & Chr(27) & "F" & Space(1) & Format(u, "dd/mm/yy") & Space(1) & "to" & Space(1) & Format(v, "dd/mm/yy"), 41, " ") + Space(137) & Padl(SR + "Pg.:" + Space(1) + CStr(pg1), 29, " ")
   Print #a, Space(16) + String(218, "-")
   'Print #a, Chr(27) + "E" + Space(16) + "Product Name" + Space(20) + "Unit" + Space(5) + Space(1) + "Packs" + Space(7) + "Net Wt.Kgs" + Space(10); "Ex-Mill" + Space(2) + "Charity" + Space(2) + " B.E.D" + Space(6) + " A.E.D" + Space(5) + "Cess" + Space(2) + "Taxable Value" + Space(6) + "Sales Tax" + Space(1) + "  Surcharge" + Space(1) + Space(2) + "Freight" + " Insurance" + Space(1) + " R-Off" + Space(5) + " Invoice Amt" + Chr(27) + "F"
   Print #a, Space(5) + Padr("Product Name", 23, " ") + Padr("Unit", 7, " ") + Padr("Packs", 6, " ") + Padl("in Kgs", 12, " ") + Padl("Rate", 11, " ") + Padl("Ex-Mill", 17, " ") + Padl("Excise", 10, " ") + Padl("EduCess", 11, " ") + Padl("HS.cess", 11, " ") + Space(1) + Padl("ForWarding", 11, " ") + Padl("Charity", 13, " ") + Padl("Value", 19, " ") + Space(1) + Padl("VAT", 11, " ") + Padl("CST", 11, " ") + Padl("M.Cess", 11, " ") + Padl("TCS", 8, " ") + Padl("Others", 7, " ") + Padl("Invoice Amt", 17, " ")
   Print #a, Space(16) + String(218, "-")
   lincnt = 9
   co = 0
End If
tot = 0: tot1 = 0: co = 0: tot3 = 0: tot4 = 0
packs = 0: nettkgs = 0: value = 0: valuetax = 0: oth = 0: cess = 0: hsc = 0: edu = 0: tcs = 0: Bed = 0: char = 0: fw = 0
others = 0
Do While Not rs1.EOF
  Set Jk = New Recordset
  If Jk.State = 1 Then Jk.Close
  'jk.Open "Select state from fa_slmas where slcode = '" & RS1("cust_code") & "'", cnn, adOpenStatic
  Jk.Open "select distinct b.state,a.ins_amt,a.rnd_off from ig_rinvhd a, fa_slmas b,ig_rinvdt c where a.divcode=c.divcode and a.inv_type=c.inv_type and a.inv_no=c.inv_no and b.slcode=a.cust_code and a.Date Between '" & Format(U, "yyyy-mm-dd") & "'  and '" & Format(V, "yyyy-mm-dd") & "' AND a.DIVCODE='" & divcode & "' and a.inv_type='" & X & "' and c.product_code = '" & rs1("Product_code") & "'", Cnn, adOpenStatic
  If rs1.RecordCount = 1 Then
     'tot1 = 0: tot2 = 0
'     tot1 = IIf(IsNull(RS1("ins_amt")), 0, RS1("ins_amt")) ' / Rc
'     tot2 = IIf(IsNull(RS1("freight")), 0, RS1("freight")) '/ Rc
'     tot3 = tot1 + tot3: tot4 = tot2 + tot4
     others = rs1("Ins_amt") + rs1("rnd_off")
     
     value_tax = 0
     total_value = 0
     value_tax = rs1("matl_value") + rs1("hscess_amt") + rs1("bed_amt") + rs1("educess_amt") + rs1("freight") + rs1("charity")
     total_value = rs1("matl_value") + rs1("bed_amt") + rs1("hscess_amt") + rs1("cess_amt") + rs1("freight") + rs1("charity") + rs1("tax_amt") + rs1("educess_amt") + others
     If Jk.EOF = False Then
        If Jk("state") = "TAMIL NADU" Then
           Print #a, Chr(27) + "E" + Space(5) + Padr(rs1("description"), 23, " ") + Padr(rs1("pack_type"), 7, " ") + Padr(CStr(rs1("packs")), 6, " ") + Padl(CStr(INF(rs1("nett_kgs"), 3)), 12, " ") + Padl(CStr(INF(rs1("Rateex"), 2)), 11, " ") + Padl(CStr(INF(rs1("matl_value"), 2)), 17, " ") + Padl(CStr(INF(rs1("Bed_amt"), 2)), 10, " ") + Padl(CStr(INF(rs1("eduCess_amt"), 2)), 11, " ") + Padl(CStr(INF(rs1("hscess_amt"), 2)), 11, " ") + Space(1) + Padl(CStr(INF(rs1("freight"), 2)), 11, " ") + Padl(CStr(INF(rs1("charity"), 2)), 13, " ") + Padl(CStr(INF(value_tax, 2)), 19, " ") + Space(1) + Padl(CStr(INF(rs1("tax_amt"), 2)), 11, " ") + Padl(" ", 11, " ") + Padl(CStr(INF(rs1("cess_amt"), 2)), 11, " ") + Padl(CStr(INF(rs1("tcs_amt"), 2)), 7, " ") + Padl(CStr(INF(others, 2)), 8, " ") + Padl(CStr(INF(total_value, 0)), 17, " ") + Chr(27) + "F"
        
           tot1 = tot1 + rs1("tax_amt")
         Else
           Print #a, Chr(27) + "E" + Space(5) + Padr(rs1("description"), 23, " ") + Padr(rs1("pack_type"), 7, " ") + Padr(CStr(rs1("packs")), 6, " ") + Padl(CStr(INF(rs1("nett_kgs"), 3)), 12, " ") + Padl(CStr(INF(rs1("Rateex"), 2)), 11, " ") + Padl(CStr(INF(rs1("matl_value"), 2)), 17, " ") + Padl(CStr(INF(rs1("Bed_amt"), 2)), 10, " ") + Padl(CStr(INF(rs1("eduCess_amt"), 2)), 11, " ") + Padl(CStr(INF(rs1("hscess_amt"), 2)), 11, " ") + Space(1) + Padl(CStr(INF(rs1("freight"), 2)), 11, " ") + Padl(CStr(INF(rs1("charity"), 2)), 13, " ") + Padl(CStr(INF(value_tax, 2)), 19, " ") + Space(1) + Padl(" ", 11, " ") + Padl(CStr(INF(rs1("tax_amt"), 2)), 11, " ") + Padl(CStr(INF(rs1("cess_amt"), 2)), 11, " ") + Padl(CStr(INF(rs1("tcs_amt"), 2)), 7, " ") + Padl(CStr(INF(others, 2)), 8, " ") + Padl(CStr(INF(total_value, 0)), 17, " ") + Chr(27) + "F"
           tot2 = tot2 + rs1("tax_amt")
        End If
     End If
     INV = INV + IIf(IsNull(total_value), 0, Padl(CStr(INF(total_value, 0)), 15, " "))
     pack = pack + rs1("packs")
     nettkgs = nettkgs + rs1("nett_kgs")
     value = value + rs1("matl_value")
     Bed = Bed + rs1("bed_amt")
     cess = cess + rs1("cess_amt")
     rate = rate + rs1("rateex")
     char = char + rs1("charity")
     fw = fw + rs1("freight")
     If rs1("educess_amt") <> "Null" Then
     'edu = edu + IIf(IsNull(RS1("educess_amt")), 0, Val(RS1("educess_amt")))
     edu = edu + IIf(IsNull(rs1("educess_amt")), 0, Padl(CStr(rs1("educess_amt")), 6, " "))
     End If
     If rs1("hscess_amt") <> "Null" Then
     hsc = hsc + IIf(IsNull(rs1("hscess_amt")), 0, Padl(CStr(rs1("hscess_amt")), 6, " "))
     End If
     valuetax = valuetax + value_tax
     If rs1("tcs_amt") <> "Null" Then
     tcs = tcs + IIf(IsNull(rs1("tcs_amt")), 0, Val(rs1("tcs_amt")))
     End If
     oth = oth + others
     lincnt = lincnt + 1
    ' tot1 = 0: tot2 = 0
'     tot1 = IIf(IsNull(RS1("ins_amt")), 0, RS1("ins_amt")) ' / Rc
'     tot2 = IIf(IsNull(RS1("freight")), 0, RS1("freight")) '/ Rc
'     tot3 = tot1 + tot3: tot4 = tot2 + tot4
     ''linCnt = linCnt + 2
  Else
'     tot1 = 0: tot2 = 0
'     tot1 = IIf(IsNull(RS1("ins_amt")), 0, RS1("ins_amt")) ' / Rc
'     tot2 = IIf(IsNull(RS1("freight")), 0, RS1("freight")) '/ Rc
'     tot3 = tot1 + tot3: tot4 = tot2 + tot4
    others = rs1("Ins_amt") + rs1("rnd_off")
    value_tax = 0
    total_value = 0
    value_tax = rs1("matl_value") + rs1("hscess_amt") + rs1("bed_amt") + rs1("educess_amt") + rs1("freight") + rs1("charity")
     total_value = rs1("matl_value") + rs1("bed_amt") + rs1("hscess_amt") + rs1("cess_amt") + rs1("freight") + rs1("charity") + rs1("tax_amt") + rs1("educess_amt") + others
     If Jk.EOF = False Then
        If Jk("state") = "TAMIL NADU" Then
           Print #a, Chr(27) + "E" + Space(5) + Padr(rs1("description"), 23, " ") + Padr(rs1("pack_type"), 7, " ") + Padr(CStr(rs1("packs")), 6, " ") + Padl(CStr(INF(rs1("nett_kgs"), 3)), 12, " ") + Padl(CStr(INF(rs1("Rateex"), 2)), 11, " ") + Padl(CStr(INF(rs1("matl_value"), 2)), 17, " ") + Padl(CStr(INF(rs1("Bed_amt"), 2)), 10, " ") + Padl(CStr(INF(rs1("eduCess_amt"), 2)), 11, " ") + Padl(CStr(INF(rs1("hscess_amt"), 2)), 11, " ") + Space(1) + Padl(CStr(INF(rs1("freight"), 2)), 11, " ") + Padl(CStr(INF(rs1("charity"), 2)), 13, " ") + Padl(CStr(INF(value_tax, 2)), 19, " ") + Space(1) + Padl(CStr(INF(rs1("tax_amt"), 2)), 11, " ") + Padl(" ", 11, " ") + Padl(CStr(INF(rs1("cess_amt"), 2)), 11, " ") + Padl(CStr(INF(rs1("tcs_amt"), 2)), 8, " ") + Padl(CStr(INF(others, 2)), 7, " ") + Padl(CStr(INF(total_value, 0)), 17, " ") + Chr(27) + "F"
           tot1 = tot1 + rs1("tax_amt")
         Else
           Print #a, Chr(27) + "E" + Space(5) + Padr(rs1("description"), 23, " ") + Padr(rs1("pack_type"), 7, " ") + Padr(CStr(rs1("packs")), 6, " ") + Padl(CStr(INF(rs1("nett_kgs"), 3)), 12, " ") + Padl(CStr(INF(rs1("Rateex"), 2)), 11, " ") + Padl(CStr(INF(rs1("matl_value"), 2)), 17, " ") + Padl(CStr(INF(rs1("Bed_amt"), 2)), 10, " ") + Padl(CStr(INF(rs1("eduCess_amt"), 2)), 11, " ") + Padl(CStr(INF(rs1("hscess_amt"), 2)), 11, " ") + Space(1) + Padl(CStr(INF(rs1("freight"), 2)), 11, " ") + Padl(CStr(INF(rs1("charity"), 2)), 13, " ") + Padl(CStr(INF(value_tax, 2)), 19, " ") + Space(1) + Padl(" ", 11, " ") + Padl(CStr(INF(rs1("tax_amt"), 2)), 11, " ") + Padl(CStr(INF(rs1("cess_amt"), 2)), 11, " ") + Padl(CStr(INF(rs1("tcs_amt"), 2)), 8, " ") + Padl(CStr(INF(others, 2)), 7, " ") + Padl(CStr(INF(total_value, 0)), 17, " ") + Chr(27) + "F"
           tot2 = tot2 + rs1("tax_amt")
        End If
     End If
     INV = INV + IIf(IsNull(total_value), 0, Padl(CStr(INF(total_value, 0)), 15, " "))
     pack = pack + rs1("packs")
     nettkgs = nettkgs + rs1("nett_kgs")
     value = value + rs1("matl_value")
     Bed = Bed + rs1("bed_amt")
     cess = cess + rs1("cess_amt")
     rate = rate + rs1("rateex")
     char = char + rs1("charity")
     fw = fw + rs1("freight")
     If rs1("educess_amt") <> "Null" Then
     'edu = edu + IIf(IsNull(RS1("educess_amt")), 0, Val(RS1("educess_amt")))
     edu = edu + IIf(IsNull(rs1("educess_amt")), 0, Padl(CStr(rs1("educess_amt")), 6, " "))
     End If
     If rs1("hscess_amt") <> "Null" Then
     hsc = hsc + IIf(IsNull(rs1("hscess_amt")), 0, Padl(CStr(rs1("hscess_amt")), 6, " "))
     End If
     valuetax = valuetax + value_tax
     If rs1("tcs_amt") <> "Null" Then
     tcs = tcs + IIf(IsNull(rs1("tcs_amt")), 0, Val(rs1("tcs_amt")))
     End If
     oth = oth + others
     
     'INV = INV + total_value
     lincnt = lincnt + 1
     co = co + 1
     If lincnt > pagelen Then
        pg1 = pg1 + 1
        Print #a, Space(12) + String(205, "-")
                    Print #a, Chr(12)
                    Print #a, Space(5) + Chr(27) + "E" + CENTRE(Trim(divname), 202, " ") + Chr(27) + "F"
                    Print #a, Space(40)
                    SR = CStr(pdate) + Space(2)
                    Print #a, Space(16) + Chr(27) + "E" + CENTRE(Trim("Abstract"), 202, " ") + Chr(27) + "F"
                    Print #a, Space(16) + String(213, "-")
                    'Print #a, Chr(27) + "E" + Space(16) + "Product Name" + Space(20) + "Unit" + Space(5) + Space(1) + "Packs" + Space(7) + "Net Wt.Kgs" + Space(10); "Ex-Mill" + Space(2) + "Charity" + Space(2) + " B.E.D" + Space(6) + " A.E.D" + Space(5) + "Cess" + Space(2) + "Taxable Value" + Space(6) + "Sales Tax" + Space(1) + "  Surcharge" + Space(1) + Space(2) + "Freight" + " Insurance" + Space(1) + " R-Off" + Space(5) + " Invoice Amt" + Chr(27) + "F"
                    Print #a, Space(5) + Padr("Product Name", 23, " ") + Padr("Unit", 7, " ") + Padr("Packs", 6, " ") + Padl("in Kgs", 12, " ") + Padl("Rate", 11, " ") + Padl("Ex-Mill", 17, " ") + Padl("Excise", 10, " ") + Padl("EduCess", 11, " ") + Padl("HS.cess", 11, " ") + Space(1) + Padl("ForWarding", 11, " ") + Padl("Charity", 13, " ") + Padl("Value", 19, " ") + Space(1) + Padl("VAT", 11, " ") + Padl("CST", 11, " ") + Padl("M.Cess", 11, " ") + Padl("TCS", 9, " ") + Padl("Others", 6, " ") + Padl("Invoice Amt", 17, " ")
                    Print #a, Space(16) + String(213, "-")
                    lincnt = 9
                        co = 0
                End If
                co = co - 1
              FLG = "y"
              If co = 0 Then
                FLG = ""
                'Print #a,
                ''linCnt = linCnt + 1
              End If
              End If

    rs1.MoveNext
Loop
'Set RS1 = New Recordset
'Set result = New Recordset
'If div = "A " Then
'
'    If x = "A" Then
'      RS1.Open "SELECT SUM(ISNULL(T1.MATL_VALUE,0)) AS MATL_VALUE, SUM(ISNULL(T1.CHARITY,0)) AS CHARITY, SUM(ISNULL(T1.CESS_AMT,0)) AS CESS_AMT,SUM(ISNULL(T1.BED_AMT,0)) AS BED_AMT, SUM(ISNULL(T1.AED_AMT,0)) AS AED_AMT ,SUM(ISNULL(T1.TAX_AMT,0)) AS TAX_AMT, SUM(ISNULL(T1.LSC_AMT,0)) AS LSC_AMT, SUM(ISNULL(T2.INS_AMT,0)) AS INS_AMT," & _
'               " SUM(ISNULL(T2.FREIGHT,0)) AS FREIGHT, SUM(ISNULL(T2.RND_OFF,0)) AS RND_OFF, SUM(ISNULL(T2.TOTAL_AMT,0)) AS TOTAL_AMT,SUM(ISNULL(T1.NETT_KGS,0)) AS NETT_KGS ,SUM(ISNULL(T1.PACKS ,0)) AS PACKS FROM (SELECT B.DIVCODE,B.INV_NO,B.INV_TYPE,B.PRODUCT_CODE," & _
'               " SUM(ISNULL(NETT_KGS,0)) AS NETT_KGS,SUM(ISNULL(PACKS,0)) AS PACKS,SUM(ISNULL(B.VALUE,0)) AS MATL_VALUE, SUM(ISNULL(B.CHARITY,0)) AS CHARITY," & _
'               " SUM(ISNULL(B.CESS_AMT,0)) AS CESS_AMT,SUM(ISNULL(B.BED_AMT,0)) AS BED_AMT, SUM(ISNULL(B.AED_AMT,0)) AS AED_AMT,SUM(ISNULL(B.TAX_AMT,0)) AS TAX_AMT, SUM(ISNULL(B.LSC_AMT,0)) AS LSC_AMT" & _
'               " FROM IG_rINVDT B  GROUP BY B.PRODUCT_CODE,B.DIVCODE,B.INV_TYPE,B.INV_NO)T1," & _
'               " (SELECT A.DIVCODE,A.INV_NO,A.INV_TYPE, SUM(ISNULL(A.INS_AMT,0)) AS INS_AMT, SUM(ISNULL(A.FREIGHT,0)) AS FREIGHT, SUM(ISNULL(A.RND_OFF,0)) AS RND_OFF,SUM(ISNULL(A.TOTAL_AMT,0))  AS TOTAL_AMT" & _
'               " FROM IG_rINVHD A WHERE A.DATE BETWEEN '" & u & "' AND  '" & v & "' and a.cust_code BETWEEN '" & W & "' AND '" & z & "'  " & _
'               " GROUP BY A.DIVCODE, A.INV_TYPE, A.INV_NO)T2,(SELECT PRODUCT_CODE, DESCRIPTION,PACK_TYPE FROM IG_RPRODUCT) T3,(SELECT PACK_TYPE,DESCRIPTION FROM IG_PACKTYPE )T4 " & _
'               " WHERE T1.DIVCODE = T2.DIVCODE AND T1.INV_NO =  T2.INV_NO AND T1.INV_TYPE = T2.INV_TYPE  AND T1.PRODUCT_CODE = T3.PRODUCT_CODE AND T3.PACK_TYPE = T4.PACK_TYPE", cnn, adOpenStatic
'    Else
'    RS1.Open "SELECT SUM(ISNULL(T1.MATL_VALUE,0)) AS MATL_VALUE, SUM(ISNULL(T1.CHARITY,0)) AS CHARITY, SUM(ISNULL(T1.CESS_AMT,0)) AS CESS_AMT,SUM(ISNULL(T1.BED_AMT,0)) AS BED_AMT, SUM(ISNULL(T1.AED_AMT,0)) AS AED_AMT ,SUM(ISNULL(T1.TAX_AMT,0)) AS TAX_AMT, SUM(ISNULL(T1.LSC_AMT,0)) AS LSC_AMT, SUM(ISNULL(T2.INS_AMT,0)) AS INS_AMT," & _
'               " SUM(ISNULL(T2.FREIGHT,0)) AS FREIGHT, SUM(ISNULL(T2.RND_OFF,0)) AS RND_OFF, SUM(ISNULL(T2.TOTAL_AMT,0)) AS TOTAL_AMT,SUM(ISNULL(T1.NETT_KGS,0)) AS NETT_KGS ,SUM(ISNULL(T1.PACKS ,0)) AS PACKS FROM (SELECT B.DIVCODE,B.INV_NO,B.INV_TYPE,B.PRODUCT_CODE," & _
'               " SUM(ISNULL(NETT_KGS,0)) AS NETT_KGS,SUM(ISNULL(PACKS,0)) AS PACKS,SUM(ISNULL(B.VALUE,0)) AS MATL_VALUE, SUM(ISNULL(B.CHARITY,0)) AS CHARITY," & _
'               " SUM(ISNULL(B.CESS_AMT,0)) AS CESS_AMT,SUM(ISNULL(B.BED_AMT,0)) AS BED_AMT, SUM(ISNULL(B.AED_AMT,0)) AS AED_AMT,SUM(ISNULL(B.TAX_AMT,0)) AS TAX_AMT, SUM(ISNULL(B.LSC_AMT,0)) AS LSC_AMT" & _
'               " FROM IG_rINVDT B WHERE B.INV_TYPE = '" & x & "'  GROUP BY B.PRODUCT_CODE,B.DIVCODE,B.INV_TYPE,B.INV_NO)T1," & _
'               " (SELECT A.DIVCODE,A.INV_NO,A.INV_TYPE, SUM(ISNULL(A.INS_AMT,0)) AS INS_AMT, SUM(ISNULL(A.FREIGHT,0)) AS FREIGHT, SUM(ISNULL(A.RND_OFF,0)) AS RND_OFF,SUM(ISNULL(A.TOTAL_AMT,0))  AS TOTAL_AMT" & _
'               " FROM IG_rINVHD A WHERE A.DATE BETWEEN '" & u & "' AND  '" & v & "' AND A.INV_TYPE = '" & x & "' and a.cust_code BETWEEN '" & W & "' AND '" & z & "'  " & _
'               " GROUP BY A.DIVCODE, A.INV_TYPE, A.INV_NO)T2,(SELECT PRODUCT_CODE, DESCRIPTION,PACK_TYPE FROM IG_RPRODUCT) T3,(SELECT PACK_TYPE,DESCRIPTION FROM IG_PACKTYPE )T4 " & _
'               " WHERE T1.DIVCODE = T2.DIVCODE AND T1.INV_NO =  T2.INV_NO AND T1.INV_TYPE = T2.INV_TYPE  AND T1.PRODUCT_CODE = T3.PRODUCT_CODE AND T3.PACK_TYPE = T4.PACK_TYPE", cnn, adOpenStatic
'    End If
'Else
'
'    If x = "A" Then
'
'               RS1.Open "SELECT SUM(ISNULL(T1.MATL_VALUE,0)) AS MATL_VALUE, SUM(ISNULL(T1.CHARITY,0)) AS CHARITY, SUM(ISNULL(T1.CESS_AMT,0)) AS CESS_AMT,SUM(ISNULL(T1.BED_AMT,0)) AS BED_AMT, SUM(ISNULL(T1.AED_AMT,0)) AS AED_AMT ,SUM(ISNULL(T1.TAX_AMT,0)) AS TAX_AMT, SUM(ISNULL(T1.LSC_AMT,0)) AS LSC_AMT, SUM(ISNULL(T2.INS_AMT,0)) AS INS_AMT," & _
'               " SUM(ISNULL(T2.FREIGHT,0)) AS FREIGHT, SUM(ISNULL(T2.RND_OFF,0)) AS RND_OFF, SUM(ISNULL(T2.TOTAL_AMT,0)) AS TOTAL_AMT,SUM(ISNULL(T1.NETT_KGS,0)) AS NETT_KGS ,SUM(ISNULL(T1.PACKS ,0)) AS PACKS FROM (SELECT B.DIVCODE,B.INV_NO,B.INV_TYPE,B.PRODUCT_CODE,SUM(ISNULL(NETT_KGS,0)) AS NETT_KGS,SUM(ISNULL(PACKS,0)) AS PACKS,SUM(ISNULL(B.VALUE,0)) AS MATL_VALUE, SUM(ISNULL(B.CHARITY,0)) AS CHARITY," & _
'               " SUM(ISNULL(B.CESS_AMT,0)) AS CESS_AMT,SUM(ISNULL(B.BED_AMT,0)) AS BED_AMT, SUM(ISNULL(B.AED_AMT,0)) AS AED_AMT,SUM(ISNULL(B.TAX_AMT,0)) AS TAX_AMT, SUM(ISNULL(B.LSC_AMT,0)) AS LSC_AMT" & _
'               " FROM IG_rINVDT B WHERE B.DIVCODE = '" & div & "'  GROUP BY B.PRODUCT_CODE,B.DIVCODE,B.INV_TYPE,B.INV_NO)T1," & _
'               " (SELECT A.DIVCODE,A.INV_NO,A.INV_TYPE, SUM(ISNULL(A.INS_AMT,0)) AS INS_AMT, SUM(ISNULL(A.FREIGHT,0)) AS FREIGHT,SUM(ISNULL(A.RND_OFF,0)) AS RND_OFF,SUM(ISNULL(A.TOTAL_AMT,0))  AS TOTAL_AMT" & _
'               " FROM IG_rINVHD A WHERE A.DATE BETWEEN '" & u & "' AND  '" & v & "' AND A.DIVCODE = '" & div & "' and a.cust_code BETWEEN '" & W & "' AND '" & z & "' " & _
'               " GROUP BY A.DIVCODE, A.INV_TYPE, A.INV_NO)T2,(SELECT PRODUCT_CODE, DESCRIPTION,PACK_TYPE FROM IG_RPRODUCT WHERE DIVCODE = '" & div & "') T3,(SELECT PACK_TYPE,DESCRIPTION FROM IG_PACKTYPE )T4 " & _
'               " WHERE T1.DIVCODE = T2.DIVCODE AND T1.INV_NO =  T2.INV_NO AND T1.INV_TYPE = T2.INV_TYPE  AND T1.PRODUCT_CODE = T3.PRODUCT_CODE AND T3.PACK_TYPE = T4.PACK_TYPE", cnn, adOpenStatic
'
'    Else
'      RS1.Open "SELECT SUM(ISNULL(T1.MATL_VALUE,0)) AS MATL_VALUE, SUM(ISNULL(T1.CHARITY,0)) AS CHARITY, SUM(ISNULL(T1.CESS_AMT,0)) AS CESS_AMT,SUM(ISNULL(T1.BED_AMT,0)) AS BED_AMT, SUM(ISNULL(T1.AED_AMT,0)) AS AED_AMT ,SUM(ISNULL(T1.TAX_AMT,0)) AS TAX_AMT, SUM(ISNULL(T1.LSC_AMT,0)) AS LSC_AMT, SUM(ISNULL(T2.INS_AMT,0)) AS INS_AMT," & _
'               " SUM(ISNULL(T2.FREIGHT,0)) AS FREIGHT, SUM(ISNULL(T2.RND_OFF,0)) AS RND_OFF, SUM(ISNULL(T2.TOTAL_AMT,0)) AS TOTAL_AMT,SUM(ISNULL(T1.NETT_KGS,0)) AS NETT_KGS ,SUM(ISNULL(T1.PACKS ,0)) AS PACKS FROM (SELECT B.DIVCODE,B.INV_NO,B.INV_TYPE,B.PRODUCT_CODE,SUM(ISNULL(NETT_KGS,0)) AS NETT_KGS,SUM(ISNULL(PACKS,0)) AS PACKS,SUM(ISNULL(B.VALUE,0)) AS MATL_VALUE, SUM(ISNULL(B.CHARITY,0)) AS CHARITY," & _
'               " SUM(ISNULL(B.CESS_AMT,0)) AS CESS_AMT,SUM(ISNULL(B.BED_AMT,0)) AS BED_AMT, SUM(ISNULL(B.AED_AMT,0)) AS AED_AMT,SUM(ISNULL(B.TAX_AMT,0)) AS TAX_AMT, SUM(ISNULL(B.LSC_AMT,0)) AS LSC_AMT" & _
'               " FROM IG_rINVDT B WHERE B.DIVCODE = '" & div & "' AND B.INV_TYPE = '" & x & "' GROUP BY B.PRODUCT_CODE,B.DIVCODE,B.INV_TYPE,B.INV_NO)T1," & _
'               " (SELECT A.DIVCODE,A.INV_NO,A.INV_TYPE, SUM(ISNULL(A.INS_AMT,0)) AS INS_AMT, SUM(ISNULL(A.FREIGHT,0)) AS FREIGHT,SUM(ISNULL(A.RND_OFF,0)) AS RND_OFF,SUM(ISNULL(A.TOTAL_AMT,0))  AS TOTAL_AMT" & _
'               " FROM IG_rINVHD A WHERE A.DATE BETWEEN '" & u & "' AND  '" & v & "' AND a.DIVCODE = '" & div & "' AND A.INV_TYPE = '" & x & "' and a.cust_code BETWEEN '" & W & "' AND '" & z & "'  " & _
'               " GROUP BY A.DIVCODE, A.INV_TYPE, A.INV_NO)T2,(SELECT PRODUCT_CODE, DESCRIPTION,PACK_TYPE FROM IG_RPRODUCT WHERE DIVCODE = '" & div & "') T3,(SELECT PACK_TYPE,DESCRIPTION FROM IG_PACKTYPE )T4 " & _
'               " WHERE T1.DIVCODE = T2.DIVCODE AND T1.INV_NO =  T2.INV_NO AND T1.INV_TYPE = T2.INV_TYPE  AND T1.PRODUCT_CODE = T3.PRODUCT_CODE AND T3.PACK_TYPE = T4.PACK_TYPE", cnn, adOpenStatic
'    End If
'
'End If
'If div = "A" Then
'    Set rsa = New Recordset
'    rsa.Open "SELECT SUM(FREIGHT) AS FREIGHT,SUM(INS_AMT) AS INS_AMT FROM IG_rINVHD WHERE DATE BETWEEN '" & Format(u, "yyyy-mm-dd") & "'  and '" & Format(v, "yyyy-mm-dd") & "' AND INV_TYPE='" & x & "' ", cnn, adOpenStatic
'Else
'    Set rsa = New Recordset
'    rsa.Open "SELECT SUM(FREIGHT) AS FREIGHT,SUM(INS_AMT) AS INS_AMT FROM IG_rINVHD WHERE DATE BETWEEN '" & Format(u, "yyyy-mm-dd") & "'  and '" & Format(v, "yyyy-mm-dd") & "' AND INV_TYPE='" & x & "' AND DIVCODE='" & div & "'", cnn, adOpenStatic
'End If
'value_tax = 0
'value_tax = (RS1("matl_value") + RS1("charity") + RS1("bed_amt") + RS1("aed_amt") + RS1("cess_amt"))
Print #a, Space(5) + String(218, "-")
Print #a, Chr(27) + "E" + Space(5) + Padr("** Grand Toal **", 17, " ") + Space(6) + Padr(" ", 7, " ") + Padr(CStr(pack), 6, " ") + Padl(CStr(INF(nettkgs, 3)), 12, " ") + Padl(CStr(INF(rate, 2)), 11, " ") + Padl(CStr(INF(value, 2)), 17, " ") + Padl(CStr(INF(Bed, 2)), 10, " ") + Padl(CStr(INF(edu, 2)), 11, " ") + Padl(CStr(INF(hsc, 2)), 11, " ") + Space(1) + Padl(CStr(INF(fw, 2)), 11, " ") + Padl(CStr(INF(char, 2)), 13, " ") + Padl(CStr(INF(valuetax, 2)), 19, " ") + Space(1) + Padl(CStr(INF(tot1, 2)), 11, " ") + Padl(CStr(INF(tot2, 2)), 11, " ") + Padl(CStr(INF(cess, 2)), 11, " ") + Padl(CStr(INF(tcs, 2)), 8, " ") + Padl(CStr(INF(oth, 2)), 7, " ") + Padl(CStr(INF(INV, 0)), 17, " ") + Chr(27) + "F"
Print #a, Space(5) + String(218, "-")
Exit Sub
countAbstract_daywisewst_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure countAbstract_daywisewst of Form wstrptform", vbInformation, head

End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Command3_Click()
    Dim Rs As Recordset
    Dim result As Recordset
    
    Set DB = New Connection
    DB.Open "PROVIDER=MSDataShape;" & connectstring
    
    U = Format(DTPicker1.value, "yyyy/mm/dd")
    V = Format(DTPicker2.value, "yyyy/mm/dd")
    If DataCombo1.Text <> "" Then
        W = Trim(Mid(DataCombo1.Text, 1, InStr(DataCombo1.Text, "-") - 1))
    Else
        W = ""
    End If
    If DataCombo2.Text <> "" Then
        z = Trim(Mid(DataCombo2.Text, 1, InStr(DataCombo1.Text, "-") - 1))
    Else
        z = ""
    End If
    Y = ""
    X = Trim(Combo1.Text)
    s = ""
    
    actcaninv = ""
    If Option1.value = True Then
        actcaninv = "A"
    ElseIf Option2.value = True Then
        actcaninv = "N"
    ElseIf Option3.value = True Then
        actcaninv = "Y"
    End If
'    Call SalesDayBook3wst(CStr(U), CStr(V), CStr(W), CStr(z), CStr(Y), CStr(x), CStr(s))

    Set result = New Recordset
    If X = "All" Then
        result.Open "select distinct a.del_date,a.inv_type,A.PARTY_CODE from ig_winvhd a,ig_winvdt b where a.divcode=b.divcode and a.inv_type=b.inv_type and a.invono=b.invono and a.divcode='" & divcode & "' and a.del_date between '" & Format(U, "yyyy-mm-dd") & "'  and '" & Format(V, "yyyy-mm-dd") & "' AND PARTY_CODE BETWEEN '" & W & "' AND '" & z & "'  and (isnull(a.cancelled,'N')='" & actcaninv & "' or 'A'='" & actcaninv & "' )   order by a.del_date,a.inv_type ", DB, adOpenStatic
    Else
        result.Open "select distinct a.del_date,a.inv_type,A.PARTY_CODE from ig_winvhd a,ig_winvdt b where a.divcode=b.divcode and a.inv_type=b.inv_type and a.invono=b.invono and a.divcode='" & divcode & "' and a.del_date between '" & Format(U, "yyyy-mm-dd") & "'  and '" & Format(V, "yyyy-mm-dd") & "' and a.inv_type='" & X & "' AND PARTY_CODE BETWEEN '" & W & "' AND '" & z & "'  and (isnull(a.cancelled,'N')='" & actcaninv & "' or 'A'='" & actcaninv & "' )    order by a.del_date,a.inv_type ", DB, adOpenStatic
    
    End If
    
    If result.RecordCount = 0 Then
        MsgBox "No Records Found", vbInformation, head
        Exit Sub
    End If
    
    On Error GoTo ErrHand
    DB.BeginTrans
    
    Set Rs = New Recordset
    Rs.Open "Select * from sysobjects where name='SS_Temp_SalesDaybook'", DB, adOpenStatic, adLockReadOnly
    
    If Not Rs.EOF Then
        DB.Execute "Drop table SS_Temp_SalesDaybook"
    End If
    
    ' Commented by mariyaiya on 27-10-17
    Set rx = New Recordset
'    rx.Open "select a.inv_type ,convert(numeric,right(a.invono,6)) as inv_no,a.del_date,a.party_code,d.slname as Cust," & _
'      " isnull(d.tinno,'') tinno,isnull(c.uom,'') unit,  c.scrdesc AS product,b.prod_code,b.RATE AS RATE_EX ," & _
'      " isnull(b.amount,0) as matl_value, isnull(a.tax,0) as tax_amt,isnull(a.bed_amt,0) as bed_amt, " & _
'      " ISNULL(a.edu_cessamt,0) edu_cessamt,isnull(a.TCS_amt,0) tcs_amt,isnull(a.itamt,0) as itamt, " & _
'      " isnull(a.totalamt,0) as TOTALAMT,  isnull(a.itscamt,0) itscamt,isnull(a.sc_amt,0) " & _
'      " scamt,isnull(a.roundoff,0) as rnd_off, sum(isnull(b.qty,0))  as kgs,taxtype=case when d.state_code=div.state_code " & _
'      " then 'VAT' else 'CST' end  " & _
'      " Into SS_Temp_SalesDaybook " & _
'      " from ig_winvhd a INNER  join ig_winvdt b on a.divcode=b.divcode and a.inv_type=b.inv_type " & _
'      " and a.invono=b.invono  inner join IG_scraptype c  on  b.divcode=c.divcode and b.prod_code=c.scrtyp left outer " & _
'      " join fa_slmas d on a.party_code=d.slcode  left OUTER join pp_divmas div on div.divcode=a.divcode   where " & _
'      " a.del_date between '" & Format(U, "yyyy-mm-dd") & "'  and '" & Format(V, "yyyy-mm-dd") & "'" & IIf(X = "All", "", " and a.inv_type='" & X & "'") & " AND A.PARTY_CODE BETWEEN '" & W & "' AND '" & z & "' Group By a.inv_type,a.invono " & _
'      " ,a.del_date,a.party_code,d.slname ,c.scrdesc ,b.prod_code,b.RATE ,isnull(b.amount,0),  isnull(a.tax,0) " & _
'      " , isnull(a.bed_amt,0) , ISNULL(a.edu_cessamt,0),isnull(a.TCS_amt,0),isnull(a.TOTALAMT,0) ,  isnull(a.itscamt,0), " & _
'      " isnull(a.itamt,0),isnull(a.sc_amt,0), isnull(a.roundoff,0), d.state_code,div.state_code,isnull(d.tinno,''), " & _
'      " isnull(c.uom,''),a.totalamt,a.matl_value,b.amount order by a.invono,d.slname,c.scrdesc", db, adOpenStatic

''10-12-2020 below code convert to SP KSP_Scarp_SalesDaybookCust

' rx.Open "select a.inv_type ,convert(numeric,right(a.invono,6)) as inv_no,a.del_date,a.party_code,d.slname as Cust," & _
'      " isnull(d.tinno,'') tinno,isnull(c.uom,'') unit,  c.scrdesc AS product,b.prod_code,b.RATE AS RATE_EX ," & _
'      " isnull(b.amount,0) as matl_value, isnull(a.tax,0) as tax_amt,sum(isnull( b.CGSTAMT,0)) as CGSTAMT , sum(isnull( b.SGSTAMT,0)) as SGSTAMT , sum(isnull( b.IGSTAMT,0)) as IGSTAMT, isnull(a.bed_amt,0) as bed_amt, " & _
'      "  isnull(b.CGSTPER,0) as CGSTPER,isnull(b.SGSTPER,0) as SGSTPER,isnull(b.IGSTPER,0) as IGSTPER,isnull(d.gstinno,0) as gstinno,isnull(d.gststatecode,0) as gststatecode,ISNULL(a.edu_cessamt,0) edu_cessamt,isnull(a.TCS_amt,0) tcs_amt,isnull(a.itamt,0) as itamt, " & _
'      " isnull(a.totalamt,0) as TOTALAMT,  isnull(a.itscamt,0) itscamt,isnull(a.sc_amt,0) " & _
'      " scamt,isnull(a.roundoff,0) as rnd_off, sum(isnull(b.qty,0))  as kgs,taxtype=case when d.state_code=div.state_code " & _
'      " then 'VAT' else 'CST' end  " & _
'      " Into SS_Temp_SalesDaybook " & _
'      " from ig_winvhd a INNER  join ig_winvdt b on a.divcode=b.divcode and a.inv_type=b.inv_type " & _
'      " and a.invono=b.invono  inner join IG_scraptype c  on  b.divcode=c.divcode and b.prod_code=c.scrtyp left outer " & _
'      " join fa_slmas d on a.party_code=d.slcode  left OUTER join pp_divmas div on div.divcode=a.divcode   where " & _
'      " a.del_date between '" & Format(U, "yyyy-mm-dd") & "'  and '" & Format(V, "yyyy-mm-dd") & "'" & IIf(X = "All", "", " and a.inv_type='" & X & "'") & " AND A.PARTY_CODE BETWEEN '" & W & "' AND '" & z & "' Group By b.CGSTPER ,b.SGSTPER,b.IGSTPER ,d.gstinno,d.gststatecode,a.inv_type,a.invono " & _
'      " ,a.del_date,a.party_code,d.slname ,c.scrdesc ,b.prod_code,b.RATE ,isnull(b.amount,0),  isnull(a.tax,0) " & _
'      " , isnull(a.bed_amt,0) , ISNULL(a.edu_cessamt,0),isnull(a.TCS_amt,0),isnull(a.TOTALAMT,0) ,  isnull(a.itscamt,0), " & _
'      " isnull(a.itamt,0),isnull(a.sc_amt,0), isnull(a.roundoff,0), d.state_code,div.state_code,isnull(d.tinno,''), " & _
'      " isnull(c.uom,''),a.totalamt,a.matl_value,b.amount order by a.invono,d.slname,c.scrdesc", db, adOpenStatic

    DB.CommitTrans
    
    Set DB = New Connection
    DB.Open connectstring
    
    Dim CryCls_ScrapSales_ScrapInvoice As New clsCrystal
    Set CryCls_ScrapSales_ScrapInvoice.cryRept = Cry_ScrapSalesDayBook
    CryCls_ScrapSales_ScrapInvoice.CrystalPrint

    CrystalReport1.Reset
    CrystalReport1.Connect = connectstring
    CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
    
    CrystalReport1.ParameterFields(0) = "@divcode; " & divcode
    CrystalReport1.ParameterFields(1) = "@fdate; " & Format(U, "YYYY/MM/DD")
    CrystalReport1.ParameterFields(2) = "@tdate; " & Format(V, "YYYY/MM/DD")
    CrystalReport1.ParameterFields(3) = "@invtype; " & X
    CrystalReport1.ParameterFields(4) = "@fcust; " & W
    CrystalReport1.ParameterFields(5) = "@tcust; " & z
    CrystalReport1.ParameterFields(6) = "@caninvflg; " & actcaninv
    
    CrystalReport1.WindowShowPrintSetupBtn = True
    CrystalReport1.WindowShowSearchBtn = True
    CrystalReport1.WindowState = crptMaximized
    
    SendKeys "{ENTER}"
    CrystalReport1.Action = 1
    CrystalReport1.PrinterCopies = 1
    Screen.MousePointer = 0
    
'10-12-2020 below code commanded
 '-------------------start
'    Set db = New Connection
'    db.Open connectstring
'
'    Dim CryCls_ScrapSales_ScrapInvoice As New clsCrystal
'    Set CryCls_ScrapSales_ScrapInvoice.cryRept = Cry_SS_Salesdaybook 'Cry_SalesDayBook_New 'Cry_salesdaybook
'    CryCls_ScrapSales_ScrapInvoice.CrystalPrint
'
'    CrystalReport1.Reset
'    CrystalReport1.Connect = connectstring
'    CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
'
''    invtyp = txtfields(5).Text
''    invno = txtfields(1).Text
'
'    CrystalReport1.ParameterFields(0) = "name; " & divname
'    CrystalReport1.ParameterFields(1) = "description; " & "Sales Daybook From " & Format(DTPicker1.value, "dd/mm/yy") & " To " & Format(DTPicker2.value, "dd/mm/yy") & ""
'    CrystalReport1.WindowShowPrintSetupBtn = True
'    CrystalReport1.WindowShowSearchBtn = True
'    CrystalReport1.WindowState = crptMaximized
'
'    SendKeys "{ENTER}"
'    CrystalReport1.Action = 1
'    CrystalReport1.PrinterCopies = 1
'    Screen.MousePointer = 0
 ''''-------------------- end
        
'    FrmRpt.PVFile = Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "\Report\Scrapsales\rpt_SalesDaybook.RPT"
'    cadd = "Sales Daybook From " & Format(DTPicker1.value, "dd/mm/yy") & " To " & Format(DTPicker2.value, "dd/mm/yy")
'    dCRindex = 10
'    FrmRpt.Show


'    With CR1
'        '.LogOnServer "pdssql.dll", "ksl-26", "Srtl", "sa", "sa"
'        .ReportFileName = Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "Report\Scrapsales\rpt_SalesDaybook.rpt"
'        .ParameterFields(0) = "name;" & divname
'        .ParameterFields(1) = "description;" & "Sales Daybook From " & Format(DTPicker1.value, "dd/mm/yy") & " To " & Format(DTPicker2.value, "dd/mm/yy") & ""
'        .PrinterCopies = 1
'        .WindowState = crptMaximized
'        SendKeys "{Enter}"
'        .Connect = connectstring
'        .Action = 1
'    End With
    Exit Sub
ErrHand:
    MsgBox err.Description, vbCritical, head
    'DB.RollbackTrans
End Sub

Private Sub Command4_Click()
    
End Sub

Private Sub Form_Load()
On Error GoTo Form_Load_Error

 Set DB = New Connection
   DB.CursorLocation = adUseClient
   DB.Open "PROVIDER=MSDataShape;" & connectstring
   DTPicker1.value = Format(Date, "DD/MM/YYYY")
   DTPicker2.value = Format(Date, "DD/MM/YYYY")
   Option1.value = True
   
   
   Set Rs = New Recordset
   Rs.Open "select 'All' as inv_type from ig_invtype union Select distinct Inv_type from ig_winvhd", DB, adOpenDynamic
   If Rs.EOF = False Then
     Do While Not Rs.EOF
       Combo1.AddItem Rs(0)
      Rs.MoveNext
     Loop
     Combo1.ListIndex = 0
   End If
  Set Rs = New Recordset
  Rs.Open "Select  distinct party_code + ' - '+ party_name as cust ,party_code from ig_winvhd where divcode='" & divcode & "' and invdt between '" & Format(yfdate, "YYYY-MM-DD") & "' and '" & Format(yldate, "YYYY-MM-DD") & "' ORDER BY PARTY_CODE ", DB, adOpenDynamic
  'rsP2.Open "select distinct b.slname +' - '+ a.cust_code As CUST,A.CUST_CODE  from ig_invhd a,fa_slmas b  where a.divcode='" & divcode & "'  and a.cust_code=b.slcode ORDER BY A.CUST_CODE", DB, adOpenStatic
  If Rs.RecordCount > 0 Then Rs.MoveFirst
            Set DataCombo1.RowSource = Rs
            DataCombo1.ListField = "cust"
            Set DataCombo2.RowSource = Rs
            DataCombo2.ListField = "cust"
            If Not Rs.EOF Then
            DataCombo1.Text = Rs(0)
            Rs.MoveLast
            DataCombo2.Text = Rs(0)
         End If
         
'            Set .DataCombo1.RowSource = rsp
'            .DataCombo1.ListField = "field"
'            Set .DataCombo2.RowSource = rsp
'            .DataCombo2.ListField = "field"
'            .DataCombo1.Text = rsp(0)
'            rsp.MoveLast
'            .DataCombo2.Text = rsp(0)



Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form salrpt", vbInformation, head

End Sub

