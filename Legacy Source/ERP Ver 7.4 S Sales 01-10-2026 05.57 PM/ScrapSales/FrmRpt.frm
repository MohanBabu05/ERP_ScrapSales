VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "CRVIEWER.DLL"
Begin VB.Form FrmRpt 
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form2"
   MDIChild        =   -1  'True
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   WindowState     =   2  'Maximized
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   7815
      Left            =   120
      TabIndex        =   0
      Top             =   195
      Width           =   8970
      DisplayGroupTree=   -1  'True
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   0   'False
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
End
Attribute VB_Name = "FrmRpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Dim reapp As CRAXDDRT.Application
'Dim Rept As CRAXDDRT.Report
'Dim RSRPT As ReportSourceRouter
'Public PVFile As String
'
'Private Sub Form_Load()
'        Set reapp = New CRAXDDRT.Application
'        Set Rept = reapp.OpenReport(PVFile, 1)
'        Set RSRPT = New ReportSourceRouter
'        Rept.DiscardSavedData
'        Rept.Database.Tables(1).SetLogOnInfo GSERVER, GSTRDBNAME, DBUSER, DBPWD
'        '"kalsofterp", , DBUSER, DBPWD
'        'Rept.Database.Tables(1).Location
'
'        RSRPT.AddReport Rept
'        CRViewer1.ReportSource = Rept
'        CRViewer1.ViewReport
'End Sub
'
'Private Sub Form_Resize()
'    CRViewer1.top = 0
'    CRViewer1.Left = 0
'    CRViewer1.Height = ScaleHeight
'    CRViewer1.Width = ScaleWidth
'End Sub

Dim RepApp As CRAXDRT.Application
Dim Rept As CRAXDRT.Report
Dim RSRRpt As ReportSourceRouter
Public RptHead As String
Public PVFile As String


Private Sub CmdPrinterSetUp_Click()
    Rept.PrinterSetup hWnd
End Sub

Private Sub Form_Load()
    Call CrystalPrint
End Sub

Private Sub Form_Resize()
On Error Resume Next
    CRViewer1.Left = 0
    CRViewer1.Top = 0
    CRViewer1.Width = Me.ScaleWidth
    CRViewer1.Height = Me.ScaleHeight
'    CmdPrinterSetUp.Left = CRViewer1.Width - CmdPrinterSetUp.Width - 200
    
End Sub

Private Sub CrystalPrint()
'On Error GoTo Err
  Set DB = New Connection
  DB = connectstring
    Dim CrxTables As CRAXDRT.DatabaseTables
    Dim crxtable As CRAXDRT.DatabaseTable
    
    Dim Crxsections As CRAXDRT.Sections
    Dim CrxSection As CRAXDRT.Section
    Dim crxSubreportObject As CRAXDRT.SubreportObject
    Dim crxSubReport As CRAXDRT.Report
    Dim i As Integer
    Dim j As Integer
    
    Set RepApp = New CRAXDRT.Application
    Set Rept = RepApp.OpenReport(PVFile, 1)
    Set RSRRpt = New ReportSourceRouter
    Rept.VerifyOnEveryPrint = True
    Rept.Database.Tables(1).SetLogOnInfo "", GSTRDBNAME, DBUser, DBPWD
   
    
    Set CrxTables = Rept.Database.Tables
    For Each crxtable In CrxTables
        With crxtable
            If .Location <> "Command" Then
                .Location = GSTRDBNAME & ".dbo." & crxtable.Name
            End If
        End With
    Next
    
   
    Set Crxsections = Rept.Sections

    For i = 1 To Crxsections.count
        Set CrxSection = Crxsections(i)
        
        For j = 1 To CrxSection.ReportObjects.count
        
            If CrxSection.ReportObjects(j).Kind = crSubreportObject Then
                Set crxSubreportObject = CrxSection.ReportObjects(j)
                
                'Open the subreport, and treat like any other report
                Set crxSubReport = crxSubreportObject.OpenSubreport
                Set CrxTables = crxSubReport.Database.Tables
                
                For Each crxtable In CrxTables
                    With crxtable
                        .SetLogOnInfo GSERVER, GSTRDBNAME, DBUser, DBPWD
                        If .Location <> "Command" Then
                            .Location = GSTRDBNAME & ".dbo." & crxtable.Name
                        End If
                    End With
                Next
            End If
        Next j
    Next i

    If Rept.HasSavedData Then Rept.DiscardSavedData
    'Rept.RecordSelectionFormula = PVSelectionFormula
    
    Set Rs = New Recordset
    Rs.Open "Select Abbr from pp_divmas where divcode='" & divcode & "'", DB, adOpenStatic
    Select Case dCRindex
    Case 10
        If Rept.ParameterFields.count > 0 Then
            Rept.ParameterFields.Item(1).AddCurrentValue divname
            Rept.ParameterFields.Item(2).AddCurrentValue divcode
'            Rept.ParameterFields.Item(3).AddCurrentValue cfdate
            SendKeys "{enter}"
        End If
        
Case 20
         If Rept.ParameterFields.count > 0 Then
                    Rept.ParameterFields.Item(1).AddCurrentValue cf1
                    Rept.ParameterFields.Item(2).AddCurrentValue crs
                    Rept.ParameterFields.Item(3).AddCurrentValue divcode
                    Rept.ParameterFields.Item(4).AddCurrentValue CNo
                    Rept.ParameterFields.Item(5).AddCurrentValue cadd
                SendKeys "{enter}"
        End If

Case 30
         If Rept.ParameterFields.count > 0 Then
                    Rept.ParameterFields.Item(1).AddCurrentValue divname
                    Rept.ParameterFields.Item(2).AddCurrentValue cfno
                    Rept.ParameterFields.Item(3).AddCurrentValue cfdate
                    Rept.ParameterFields.Item(4).AddCurrentValue divcode
                SendKeys "{enter}"
        End If
    End Select
   
    RSRRpt.AddReport Rept
    DoEvents
    CRViewer1.ReportSource = Rept
    SendKeys "{enter}"
    CRViewer1.ViewReport
    PVReportTitle = ""
    CRViewer1.Zoom 100
err:
    If err Then MsgBox "Contact Administrator...!" & err.Description, vbCritical, "Error..."
End Sub



