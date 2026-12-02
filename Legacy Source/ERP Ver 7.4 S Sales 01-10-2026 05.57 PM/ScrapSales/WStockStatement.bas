Attribute VB_Name = "WStockStatement"
Dim opf As New Recordset
Dim opf1 As New Recordset
Dim op1, op2, op3, op4, op5, op6, op7, op8, op9, op10 As Double
Dim rsp As New Recordset
Dim Namers As Recordset
Dim VarName As String
Dim rsp1 As New Recordset
Dim pg1 As Integer
Dim a As Integer
Dim co As Integer
Dim Sno As Integer
Dim rundate As String
Public Sub WStockReport(T_Date As String, F_DATE As String)
Dim rs1 As Recordset
Dim RS2 As Recordset
Dim result As Recordset
Dim RPTV As Report.ReportView
Dim SR As String
Dim tot1 As Double
Dim tot4 As Double
Dim tot7 As Double
Dim tot10 As Double
Dim total As Double
Dim Cnn As Connection
Set Cnn = New Connection
rundate = T_Date
Cnn.Provider = "MSDATASHAPE"
Cnn.Open connectstring
Set RPTV = New Report.ReportView
a = FreeFile
Close #a
Close
'Open "C:\WStkRep.txt" For Output As #a
Open KALFOLDERDATA & "\WStkRep.TXT" For Output As #a
pg1 = 1
co = 0
Call WRepHeader(pg1, co, T_Date)
'----------------------------------------------------------------------------------
'                           Waste STOCK REPORT
'----------------------------------------------------------------------------------
Wastestock:
c = 0
op1 = 0
dy1 = 0
pr1 = 0
cl1 = 0
tot_bag1 = 0
Set rs = New Recordset
'rs.Open "select a.product_code,b.description,c.description 'Unit',sum(oppacks)opening,sum(prodpacks)production,sum(desp_packs)delivery,sum(oppacks)+sum(prodpacks)-sum(desp_packs) Closing from( " & _
    "select product_code,sum(prod_packs)-sum(desp_packs) oppacks,sum(prod_kgs)-sum(desp_kgs) opkg,0 as prodpacks,0 as prodkgs,0 as desp_packs,0 as desp_kgs from yarnstock where date <'" & Format(rundate, "yyyy-mm-dd") & "'  group by product_code union " & _
    "select product_code,0 oppacks,0 opkg,sum(prod_packs) as prodpacks,sum(prod_kgs) as prodkgs,sum(desp_packs) as desp_packs,sum(desp_kgs) as desp_kgs from yarnstock where date='" & Format(rundate, "yyyy-mm-dd") & "' group by product_code " & _
    ") a,ig_product b,ig_packtype c where a.product_code=b.product_code and b.pack_type=c.pack_type  and a.product_code like 'W%' AND (oppacks>0 or prodpacks>0 or desp_packs>0 )group by a.product_code,b.description,c.description", cnn, adOpenStatic

Set rs = New Recordset
rs.Open " SELECT PRODUCT_CODE,SUM(OPENPACK) AS OPENPACK,SUM(OPENING) AS OPENING,SUM(RECPACK) AS RECPACK,SUM(RECEIPTS) AS RECEIPTS,SUM(PPROD_PACKS) AS PPROD_PACKS,SUM(PROD_ISS) AS PROD_ISS,SUM(TPROD_PACKS) AS TPROD_PACKS,SUM(TRN_ISS) AS TRN_ISS,SUM(SPROD_PACKS) AS SPROD_PACKS,SUM(SAL_ISS) AS SAL_ISS,SUM(OPENPACK)+SUM(RECPACK)-SUM(PPROD_PACKS)-SUM(TPROD_PACKS)-SUM(SPROD_PACKS) CLOSEPACK,SUM(OPENING)+SUM(RECEIPTS)-SUM(PROD_ISS)-SUM(TRN_ISS)-SUM(SAL_ISS) CLOSEKGS" & _
        " From" & _
        " (" & _
        "  SELECT PRODUCT_CODE,DATE,SUM(PROD_PACKS-(PPROD_PACKS+TPROD_PACKS+SPROD_PACKS)) OPENPACK,SUM(RECEIPTS-(PROD_ISS+TRN_ISS+SAL_ISS)) AS OPENING,0 AS RECPACK,0 AS RECEIPTS,0 AS PPROD_PACKS,0 AS PROD_ISS,0 AS TPROD_PACKS,0 AS TRN_ISS,0 AS SPROD_PACKS,0 AS SAL_ISS FROM YARNSTOCK1 WHERE DATE < '" & Format(T_Date, "YYYY-MM-DD") & "' GROUP BY DATE,PRODUCT_CODE " & _
        "  Union" & _
        "  SELECT PRODUCT_CODE,DATE,0 AS OPENPACK,0 AS OPENING,SUM(PROD_PACKS) AS RECPACK,SUM(RECEIPTS) AS RECEIPTS,0 AS PPROD_PACKS,0 AS PROD_ISS,0 AS TPROD_PACKS,0 AS TRN_ISS,0 AS SPROD_PACKS,0 AS SAL_ISS FROM YARNSTOCK1 WHERE DATE BETWEEN '" & Format(T_Date, "YYYY-MM-DD") & "' AND '" & Format(T_Date, "YYYY-MM-DD") & "' GROUP BY DATE ,PRODUCT_CODE " & _
        "  Union" & _
        "  SELECT PRODUCT_CODE,DATE,0 AS OPENPACK,0 AS OPENING,0 AS RECPACK,0 AS RECEIPTS,SUM(PPROD_PACKS) AS PPROD_PACKS,SUM(PROD_ISS) AS PROD_ISS,0 AS TPROD_PACKS,0 AS TRN_ISS,0 AS SPROD_PACKS,0 AS SAL_ISS FROM YARNSTOCK1 WHERE DATE BETWEEN '" & Format(T_Date, "YYYY-MM-DD") & "' AND '" & Format(T_Date, "YYYY-MM-DD") & "' GROUP BY DATE,PRODUCT_CODE " & _
        "  Union" & _
        "  SELECT PRODUCT_CODE,DATE,0 AS OPENPACK,0 AS OPENING,0 AS RECPACK,0 AS RECEIPTS,0 AS PPROD_PACKS,0 AS PROD_ISS,SUM(TPROD_PACKS) AS TPROD_PACKS,SUM(TRN_ISS) AS TRN_ISS,0 AS SPROD_PACKS,0 AS SAL_ISS FROM YARNSTOCK1 WHERE DATE BETWEEN '" & Format(T_Date, "YYYY-MM-DD") & "' AND '" & Format(T_Date, "YYYY-MM-DD") & "' GROUP BY DATE,PRODUCT_CODE  " & _
        "  Union" & _
        "  SELECT PRODUCT_CODE,DATE,0 AS OPENPACK,0 AS OPENING,0 AS RECPACK,0 AS RECEIPTS,0 AS PPROD_PACKS,0 AS PROD_ISS,0 AS TPROD_PACKS,0 AS TRN_ISS,SUM(SPROD_PACKS) AS SPROD_PACKS,SUM(SAL_ISS) AS SAL_ISS FROM YARNSTOCK1 WHERE DATE BETWEEN '" & Format(T_Date, "YYYY-MM-DD") & "' AND '" & Format(T_Date, "YYYY-MM-DD") & "' GROUP BY DATE ,PRODUCT_CODE " & _
        " ) A" & _
        " GROUP BY PRODUCT_CODE", Cnn, adOpenStatic


If rs.EOF Then
    MsgBox "No Records Found", vbInformation, head
    Exit Sub
End If
    If co > pagelen - 5 Then
        Print #a, Chr(12)
        co = 0
    End If
    Print #a, Space(5) + "WASTE NAME             O.B.       RECEIPT             TRANSFER   SALES     C.BAL"
    co = co + 1
    Print #a, Space(5) + String(80, "-")
    co = co + 1
    TOTOP = 0
    TOTRE = 0
    TOTPR = 0
    TOTTR = 0
    TOTSA = 0
    TOTCL = 0
    Do While Not rs.EOF
        Set Namers = New Recordset
        Namers.Open "SELECT DESCRIPTION FROM IG_PRODUCT WHERE  PRODUCT_CODE ='" & rs(0) & "'", Cnn, adOpenStatic
        Sno = Sno + 1
        Print #a, Space(5); Padr(Namers(0), 16, " "); Padl(rs("OPENING"), 10, " "); Padl(rs("RECEIPTS"), 15, " "); Padl(" ", 8, " "); Padl(rs("TRN_ISS"), 13, " "); Padl(rs("SAL_ISS"), 8, " "); Padl(rs("CLOSEKGS"), 10, " ")
        TOTOP = TOTOP + rs("OPENING")
        TOTRE = TOTRE + rs("RECEIPTS")
        TOTPR = TOTPR + rs("PROD_ISS")
        TOTTR = TOTTR + rs("TRN_ISS")
        TOTSA = TOTSA + rs("SAL_ISS")
        TOTCL = TOTCL + rs("CLOSEKGS")
        rs.MoveNext
        If co >= pagelen And Not rs.EOF Then
            Print #a, Space(5) + String(80, "-")
            Print #a, Chr(12)
            pg1 = pg1 + 1
            Print #a, Space(5) + String(80, "-")
            Print #a, Space(5) + "WASTE NAME             O.B.       RECEIPT    PRDN     TRANSFER   SALES     C.BAL"
            co = co + 1
            Print #a, Space(5) + String(80, "-")
            co = 2
        End If
    Loop
Print #a,
co = co + 1
Print #a, Space(5) + String(80, "-")
co = co + 1
Print #a, Space(5); Padr("GRNAD TOTAL ", 16, " "); Padl(TOTOP, 10, " "); Padl(TOTRE, 15, " "); Padl(INF(0, 0), 8, " "); Padl(TOTTR, 13, " "); Padl(TOTSA, 8, " "); Padl(TOTCL, 10, " ")
co = co + 1
Print #a, Space(5) + String(80, "-")
co = co + 1

Last1:
    Print #a, Chr(12)
    Close
    Close #a
'    a = FreeFile
'    Open "c:\WStkRep.bat" For Output As #a
'    Print #a, "cd\"
'    Print #a, "c:"
'    Print #a, "cd\"
'    Print #a, "type WStkRep.txt>prn"
'    Close #a
'    RPTV.txtfile = "c:\WStkRep.txt"
'    RPTV.Batfile = "c:\WStkRep.bat"
a = FreeFile
Call KALBATPROCESS("WStkRep")
End Sub
Public Sub WRepHeader(pg1 As Integer, co As Integer, V As String)
co = 0
Print #a, Space(5) + Chr(27) + "E" + CENTRE(divname, 80, " ") + Chr(27) + "F"
'Print #a, Space(5); CENTRE("Date :" + rundate, 78, " ")
SR = CStr(pdate) + Space(2)
Print #a,
Print #a, Space(5); Chr(27); "E"; "Waste Stock on Date " & rundate; Chr(27); "F"; Space(34) & "Pg.No :" + Space(1) + CStr(pg1)
Print #a, Space(5) + String(80, "-")
co = co + 4
End Sub
