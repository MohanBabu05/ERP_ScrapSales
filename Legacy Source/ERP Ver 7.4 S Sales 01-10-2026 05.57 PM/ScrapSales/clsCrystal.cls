VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsCrystal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Dim RepApp As CRAXDRT.Application
Dim Rept As CRAXDRT.Report
Dim RSRRpt As ReportSourceRouter
Public RptHead As String
Public PVFile As String
Public cryRept As CRAXDRT.Report

Public Sub CrystalPrint()
'On Error GoTo Err


    Dim CrxTables As CRAXDRT.DatabaseTables
    Dim crxtable As CRAXDRT.DatabaseTable
    
    Dim Crxsections As CRAXDRT.Sections
    Dim CrxSection As CRAXDRT.Section
    Dim crxSubreportObject As CRAXDRT.SubreportObject
    Dim crxSubReport As CRAXDRT.Report
    Dim I As Integer
    Dim j As Integer
    
    Set RepApp = New CRAXDRT.Application
    Set Rept = cryRept
    Set RSRRpt = New ReportSourceRouter
    Rept.VerifyOnEveryPrint = True
  
    Rept.Database.Tables(1).SetLogOnInfo GSERVER, GSTRDBNAME, DBUser, DBPWD
      
    Set CrxTables = Rept.Database.Tables
    For Each crxtable In CrxTables
        With crxtable
            If .Location <> "Command" Then
                .Location = GSTRDBNAME & ".dbo." & crxtable.Name
                Rept.Database.Tables(1).SetLogOnInfo GSERVER, GSTRDBNAME, DBUser, DBPWD
            End If
        End With
    Next
    
   
    Set Crxsections = Rept.Sections

    For I = 1 To Crxsections.count
        Set CrxSection = Crxsections(I)
        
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
                            Rept.Database.Tables(1).SetLogOnInfo GSERVER, GSTRDBNAME, DBUser, DBPWD
                        End If
                    End With
                Next
            End If
        Next j
    Next I

    If Rept.HasSavedData Then Rept.DiscardSavedData
    'Rept.RecordSelectionFormula = PVSelectionFormula
    
    Rept.SaveAs KALFOLDERDATA & "ScrapSales.rpt", cr80FileFormat
 
    
err:
    If err Then MsgBox "Contact Administrator...!" & err.Description, vbCritical, "Error..."
End Sub




