VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0002E558-0000-0000-C000-000000000046}#1.1#0"; "OWC11.DLL"
Begin VB.Form Frm_Rpt_Pivot 
   Caption         =   "Scarp Invoice List"
   ClientHeight    =   3030
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4560
   LinkTopic       =   "Form11"
   ScaleHeight     =   3030
   ScaleWidth      =   4560
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin OWC11.PivotTable PivotTable1 
      Height          =   9135
      Left            =   120
      OleObjectBlob   =   "Frm_Rpt_Pivot.frx":0000
      TabIndex        =   6
      Top             =   600
      Width           =   16170
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Ok"
      Height          =   375
      Left            =   4344
      TabIndex        =   2
      Top             =   80
      Width           =   735
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Exit"
      Height          =   375
      Left            =   5160
      TabIndex        =   1
      Top             =   80
      Width           =   735
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   1050
      TabIndex        =   3
      Top             =   80
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   221315073
      CurrentDate     =   42530
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   375
      Left            =   2925
      TabIndex        =   4
      Top             =   80
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   221315073
      CurrentDate     =   42530
   End
   Begin VB.Label Date 
      Caption         =   "Date From "
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "To"
      Height          =   255
      Left            =   2475
      TabIndex        =   5
      Top             =   120
      Width           =   375
   End
End
Attribute VB_Name = "Frm_Rpt_Pivot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Dim cnnConnection As Object
Dim strconnect As String
Dim Rs As Recordset
Dim rs1 As Recordset
Dim RS2 As Recordset
Dim rs3 As Recordset
Dim rs4 As Recordset
Dim rs5 As Recordset
Dim rs6 As Recordset
Dim DB As Connection

Private Sub Command1_Click()
   Dim strProvider As String
   Dim view As PivotView
   Dim fsets As PivotFieldSets
   Dim c As Object
   Dim newtotal As PivotTotal
   Dim DB As New Connection
   Set DB = New Connection
   DB.Open connectstring
  
   strProvider = "Microsoft.Jet.OLEDB.4.0"
   ' Create an ADO object
   Set cnnConnection = CreateObject("ADODB.Connection")
   ' Set the provider and open the connection to the database
   cnnConnection.Provider = strProvider
   strconnect = "provider=sqloledb;data source=" & GSERVER & ";initial catalog=" & GSTRDBNAME & ";User ID=" & DBUser & ";Password=" & DBPWD & ""
   cnnConnection.Open strconnect ', "" & gl_userId & "", "" & gl_Passwd & ""
   ' Set the pivot table's connection string to the cnnConnection's connection string
   PivotTable1.ConnectionString = connectstring 'cnnConnection.ConnectionString
   ' SQL statement to get everything from table1



   PivotTable1.CommandText = "SELECT * from  Vw_ScrapInvoiceDetails where divcode='" & divcode & "' and Invoice_Date between '" & Format(DTPicker1.value, "yyyy-mm-dd") & "' and '" & Format(DTPicker2.value, "yyyy-mm-dd") & "' "
   ' Get variables from the pivot table
   Set view = PivotTable1.ActiveView
   Set fsets = PivotTable1.ActiveView.FieldSets
   Set c = PivotTable1.Constants
   ' view.TotalForeColor = vbBlue
   'view.TotalForeColor = vbRed
   view.FieldLabelBackColor = vbWhite
   ' Add Category to the Row axis and Item to the Column axis
   view.RowAxis.InsertFieldSet fsets("Invoice_No")
    view.RowAxis.InsertFieldSet fsets("Customer_Name")
   view.RowAxis.InsertFieldSet fsets("Unit")
    view.RowAxis.InsertFieldSet fsets("RATE_EX")
   ' view.ColumnAxis.InsertFieldSet fsets("Unit")

   ' Add a new total - Sum of Price
   
 ''
   
   Set newtotal = view.AddTotal("Total Qty", view.FieldSets("Quantity").Fields(0), c.plFunctionSum)
   view.DataAxis.InsertTotal newtotal
    
   Set newtotal = view.AddTotal("TOTAL_AMT", view.FieldSets("TOTAL_AMT").Fields(0), c.plFunctionSum)
   view.DataAxis.InsertTotal newtotal
  
    With view
        .Totals("Total_Amt").NumberFormat = "0.00"
        .Totals("Total Qty").NumberFormat = "0.000"
    End With
  
   'view.DataAxis.InsertFieldSet view.FieldSets("Sales Qty in MT")
      
   ' Set some visual properties
   PivotTable1.DisplayExpandIndicator = False
   PivotTable1.DisplayFieldList = False
   PivotTable1.AllowDetails = False
   
 
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Load()
    DTPicker1.value = yfdate
    DTPicker2.value = pdate
   ' Call OpenConnection
    Set Rs = New Recordset
    Set DB = New Connection
    DB.CursorLocation = adUseClient
    DB.Open connectstring

End Sub

Private Sub Form_Terminate()
  ' Remove reference to the ADO object
  Set cnnConnection = Nothing
End Sub

Private Sub PivotTable1_DblClick()
   Dim sel As Object
   Dim pivotagg As PivotAggregate
   Dim sTotal As String
   Dim sColName As String
   Dim sRowName As String

   Dim sMsg As String
   
   ' Get the selection object you double-clicked on
   Set sel = PivotTable1.Selection
   ' If it is a aggregate, you can find information about it
   If TypeName(sel) = "PivotAggregates" Then
      ' Select the first item

      Set pivotagg = sel.Item(0)
      ' Display the value
      MsgBox "The cell you double-clicked has a value of '" & pivotagg.value & "'.", vbInformation, "Value of Cell"
      
      ' Get variables from the cell
      sTotal = pivotagg.total.Caption
      sColName = pivotagg.Cell.ColumnMember.Caption
      sRowName = pivotagg.Cell.RowMember.Caption
      
      ' Display the row and column name
      sMsg = "The value is " & sTotal & " by " & sRowName & " by " & sColName
      MsgBox sMsg, vbInformation, "Value Info"
   End If
End Sub




