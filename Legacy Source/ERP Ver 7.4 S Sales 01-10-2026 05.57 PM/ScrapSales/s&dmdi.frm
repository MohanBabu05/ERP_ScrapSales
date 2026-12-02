VERSION 5.00
Begin VB.MDIForm MDIInvg 
   BackColor       =   &H8000000C&
   Caption         =   "Scrap Sales "
   ClientHeight    =   6525
   ClientLeft      =   165
   ClientTop       =   150
   ClientWidth     =   10305
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Timer MDITimerChk 
      Left            =   8520
      Top             =   2760
   End
   Begin VB.Menu Mnumaster 
      Caption         =   "&Masters   "
      Begin VB.Menu mnucust 
         Caption         =   "&1. Customer"
      End
   End
   Begin VB.Menu mnutrany 
      Caption         =   "  &Transactions   "
      Begin VB.Menu mnu_recepit 
         Caption         =   "&1. Scrap Receipt"
      End
      Begin VB.Menu scinvoice 
         Caption         =   "&2. Scrap Invoice"
      End
      Begin VB.Menu mnuoutpass 
         Caption         =   "&3. Scrap OutPass"
      End
   End
   Begin VB.Menu MnuReports 
      Caption         =   "  &Reports   "
      Begin VB.Menu mnu_daily 
         Caption         =   "& Daily"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuscrap 
         Caption         =   "&1. ScrapInvoice"
         Begin VB.Menu mnuscrap_Plain 
            Caption         =   "&a. Plain Print"
         End
         Begin VB.Menu mnuscrap_preprint 
            Caption         =   "&b. Pre Print "
         End
      End
      Begin VB.Menu mnucheck 
         Caption         =   "&2. Check List"
      End
      Begin VB.Menu mnucovering 
         Caption         =   "&3. Covering Letter"
      End
      Begin VB.Menu mniSalesBook 
         Caption         =   "&4. Sales Day Book"
      End
      Begin VB.Menu Mnu_CustRpt 
         Caption         =   "-"
      End
      Begin VB.Menu mnu_perioical 
         Caption         =   "& Periodical"
         Visible         =   0   'False
      End
      Begin VB.Menu Mnu_VatRpt 
         Caption         =   "&5. VAT Report"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuRecReg 
         Caption         =   "&5. Receipt Register"
         Begin VB.Menu mnu_recdtwise 
            Caption         =   "&a. Datewise"
         End
         Begin VB.Menu mnu_recdeptwise 
            Caption         =   "&b. Departmentwise"
         End
      End
      Begin VB.Menu mnu_StockStatement 
         Caption         =   "&6. Stock Statement"
      End
      Begin VB.Menu mnu_StockonDaterpt 
         Caption         =   "&7. Stock on Date"
      End
      Begin VB.Menu mnusalesrate 
         Caption         =   "&8. Sales Rate"
      End
      Begin VB.Menu mnu_delchallan 
         Caption         =   "&9. Delivery Challan"
      End
   End
   Begin VB.Menu mnu_queries 
      Caption         =   "  &Queries"
      Begin VB.Menu mnu_queries_invoicedet 
         Caption         =   "1. Invoice Details"
      End
      Begin VB.Menu mnu_SalesTRansactionPivot 
         Caption         =   "2. Sales Transaction"
      End
   End
   Begin VB.Menu MnuSet 
      Caption         =   "  &Setup   "
      Begin VB.Menu mnuUnit 
         Caption         =   "&1. Unit"
      End
      Begin VB.Menu mnup 
         Caption         =   "&2. Product Type"
      End
      Begin VB.Menu mnutax 
         Caption         =   "&3. Tax"
      End
      Begin VB.Menu mnucex 
         Caption         =   "&4. Invoice Group"
      End
      Begin VB.Menu mnucomm 
         Caption         =   "&5. Invoice Type"
      End
      Begin VB.Menu srtype 
         Caption         =   "&6. Scrap Type"
      End
      Begin VB.Menu srrate 
         Caption         =   "&7. Scrap Rate"
      End
      Begin VB.Menu mnu_DelAdd 
         Caption         =   "&8. Delivery Address"
      End
      Begin VB.Menu mnu_hsn 
         Caption         =   "&9. HSN"
      End
      Begin VB.Menu aa 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuuserlvl 
         Caption         =   "&9. User Level"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuhoukp 
      Caption         =   "   &House Keeping  "
      Begin VB.Menu mnuparameter 
         Caption         =   "&1. Parameter"
      End
      Begin VB.Menu mnupdt 
         Caption         =   "&2. Processing Date"
      End
      Begin VB.Menu b1 
         Caption         =   "-"
      End
      Begin VB.Menu mnu_help 
         Caption         =   "&3. Help"
      End
   End
   Begin VB.Menu mnuWindow 
      Caption         =   "  &Windows  "
      WindowList      =   -1  'True
   End
   Begin VB.Menu mnuexit1 
      Caption         =   "  &Exit  "
      Begin VB.Menu mnuLogoff 
         Caption         =   "&a. Logoff"
      End
      Begin VB.Menu mnuexit 
         Caption         =   "&b. Exit"
      End
   End
End
Attribute VB_Name = "MDIInvg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim PAGEIN As Integer
Dim rep As Report.ReportView
'Dim dv1 As New DataEnvironment1
Dim cn As Connection
Dim DB As Connection
Dim fileno As Integer

Private Sub av_Click()
    Screen.MousePointer = vbHourglass
    wasteinvoice.Show
    Screen.MousePointer = vbArrow
End Sub
Private Sub MasCust_Click()
    If Record_Exists("FA_PRTY where crdrflg like 'D%'", "Please Define the Partytype") = False Then
        Exit Sub
    Else
        Screen.MousePointer = vbHourglass
        frmCustomer.Show
        Screen.MousePointer = vbArrow
    End If
End Sub

Private Sub MasProd_Click()
 
If Record_Exists("ig_producttype", "Please define the Producttype") = False Then Exit Sub
If Record_Exists("ig_tax", "Please Update the Tax") = False Then Exit Sub
Product.Show
End Sub


Private Sub balewiserep_Click()
    Screen.MousePointer = 11
    BalewiseStock.Show
    Screen.MousePointer = 0
End Sub
Private Sub MDIForm_Activate()
On Error GoTo MDIForm_Activate_Error
If IsFormLoaded = True Then Exit Sub
    If UCase(CustId) = "SARANYA" Or UCase(CustId) = "JTCL" Or UCase(CustId) = "NATURAL" Or UCase(CustId) = UCase("cheran") Or UCase(CustId) = "SKS" Then
        mnu_recepit.Visible = True
        scinvoice.Caption = "&2. Scrap Invoice"
        mnuoutpass.Caption = "&3. Scrap OutPass"
        If UCase(CustId) = UCase("cheran") Then
            mnu_StockonDaterpt.Visible = True
        End If
    ElseIf UCase(CustId) = "MAHADEV" Then
        mnu_recepit.Visible = False
        scinvoice.Caption = "&1. Scrap Invoice"
        mnuoutpass.Caption = "&2. Scrap OutPass"
        mnuscrap.Visible = False
        mnuRecReg.Visible = False
        mnu_StockonDaterpt.Visible = False
        mnu_StockStatement.Visible = False
        mnucheck.Visible = False
        mnucovering.Caption = "1. Covering Letter"
        mniSalesBook.Caption = "2. Sales Day Book"
        mnusalesrate.Caption = "3. Sales Rate"
        mnu_delchallan.Caption = "4. Delivery Challan"
     ElseIf UCase(CustId) = "SSVDB" Then
        mnu_StockStatement.Visible = False
        mnu_StockonDaterpt.Visible = False
        mnusalesrate.Caption = "6. Sales Rate"
        mnu_delchallan.Caption = "7. Delivery Challan"
    ElseIf UCase(CustId) = "ROHITH" Then
        mnu_recepit.Visible = False
        scinvoice.Caption = "&1. Scrap Invoice"
        mnuoutpass.Caption = "&2. Scrap OutPass"
        mnuRecReg.Visible = False
        mnu_StockStatement.Visible = False
        mnu_StockonDaterpt.Visible = False
        mnusalesrate.Caption = "&5. Sales Rate"
        mnu_delchallan.Caption = "&6. Delivery Challan"
    Else
        mnu_recepit.Visible = False
        scinvoice.Caption = "&1. Scrap Invoice"
        mnuoutpass.Caption = "&2. Scrap OutPass"
        mnuRecReg.Visible = False
        mnu_StockStatement.Caption = "&5. Stock Statement"
        mnu_StockonDaterpt.Caption = "&6. Stock on Date"
        mnusalesrate.Caption = "&7. Sales Rate"
        mnu_delchallan.Caption = "&8. Delivery Challan"
 

    End If
    PPCUserLevel                '* UserLevel
    Call DIS
Exit Sub
MDIForm_Activate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure MDIForm_Activate of Form Pordmain", vbInformation, head
End Sub


Private Sub MDIForm_Load()
    Me.Caption = "Scrap Invoicing System " & DivAbbr & " (" & Right(yfdate, 4) & " - " & Right(yldate, 4) & ")"
    Me.Height = 7215
    Me.Left = -45
    Me.Width = 9705
    Me.Top = 0
    Me.WindowState = Normal
   Call Open_conn
   
   Autologoff = "N"
     intervalMinutes = -1
    Set rsparam = New Recordset
     rsparam.Open "select  isnull(IdleMinutes,900) IdleMinutes ,isnull(IdleTimerFlg ,0) IdleTimerFlg from pp_passwd where divcode='" & Divcode & "' and user_id='" & usrid & "' and module='" & ModuleNo & "'", DB
      If Not rsparam.EOF Then
        If rsparam(1) = 1 Then
            Autologoff = "Y"
            IdealMinutes = rsparam(0)
            MDITimerChk.Enabled = True
            MDITimerChk.Interval = CLng(1000) * 60
        Else
            Autologoff = "N"
            MDITimerChk.Enabled = True
            MDITimerChk.Interval = CLng(1000) * 60
            MDITimerChk.Enabled = False
        End If
    End If
    
     If UCase(CustId) = "SSVDB" Then
          Me.Picture = LoadPicture("" & App.Path & "\ScrapImage.jpg")
    
     End If
     
'    Call DIS
End Sub

Private Sub mnucdnfactor_Click()
Screen.MousePointer = 11
CDDNfactor.Show
Screen.MousePointer = 0
End Sub

Private Sub mnucexinv_Click()
    
    CexInvType.Show
End Sub

Private Sub mnucontract_Click()
    If Record_Exists("ig_area", "Please Define Area") = False Then Exit Sub
    If Record_Exists("ig_product Where divcode = '" & Divcode & "'", "Please Define Product") = False Then Exit Sub
    If Record_Exists("ig_conttype", "No Records Found in ContractType") = False Then Exit Sub
    Screen.MousePointer = 11
    'Dim f As New frmcontract
    'f.Show
    Screen.MousePointer = 0
End Sub



Private Sub mnudeliveryaddress_Click()
If Record_Exists("ig_area", "Please update the Area details") = False Then
Exit Sub
Else
Screen.MousePointer = vbHourglass
Screen.MousePointer = vbArrow
End If
End Sub

Private Sub mnuDeliveryOrder_Click()
    'If Record_Exists("ig_botype", "Please Define Delivery Order Type") = False Then Exit Sub
    'If Record_Exists("ig_doccontrol where divcode='" & divcode & "'", "Record not found in doccontrol") = False Then Exit Sub
    'If Record_Exists("IG_product where divcode='" & divcode & "'", "Please Define the product") = False Then Exit Sub
    'Delorder.Show
End Sub

Private Sub mnudot_Click()
    frmDoType.Show
End Sub

Private Sub mnuDutyTran_Click()
    If Record_Exists("ig_dutytype", "Please Define Duty Type") = False Then Exit Sub
    dutytrn.Show
End Sub

Private Sub mnuFinalInvoice_Click()
If Record_Exists("IG_FINVTYPE WHERE DIVCODE='" & Divcode & "'", "Please Define Final Invoice Type") = False Then Exit Sub
If Record_Exists("IG_cdstock WHERE DIVCODE='" & Divcode & "'", "Stock Not Found") = False Then Exit Sub
FinalInv.Show
End Sub

Private Sub mnufit_Click()
    If Record_Exists("IG_param WHERE DIVCODE='" & Divcode & "'", "Please Define Parameter") = False Then Exit Sub
    If Record_Exists("fa_slmas where slcode like 'D%'", "Customer Not Found") = False Then Exit Sub
    Screen.MousePointer = 11
    Screen.MousePointer = 0
End Sub


Private Sub mnuinvoice_Click()
    If Record_Exists("IG_INVTYPE WHERE DIVCODE='" & Divcode & "'", "Please Define Invoice Type") = False Then Exit Sub
    If Record_Exists("IG_CEXINVTYPE WHERE DIVCODE='" & Divcode & "'", "Please Define Central Exise Invoice Type") = False Then Exit Sub
    If Record_Exists("IG_bank", "Please Define Bank") = False Then Exit Sub
    If Record_Exists("IG_product where divcode='" & Divcode & "'", "Please Define the product") = False Then Exit Sub
    Invoice.Show
    'InvoiceConfirm.Show
End Sub

Private Sub mnuinvoicetype_Click()
Screen.MousePointer = 11

Screen.MousePointer = 0
End Sub

Private Sub mnuinvtype_Click()
If Record_Exists("ig_param", "Please update the Param Details") = False Then
    Exit Sub
Else
    Screen.MousePointer = 11
    InvType.Show
    Screen.MousePointer = 0
End If
End Sub

Private Sub mnuitemCarrier_Click()
If Record_Exists("ig_area", "Please update the Area details") = False Then
Exit Sub
Else
Screen.MousePointer = vbHourglass

Screen.MousePointer = vbArrow
End If
End Sub

Private Sub mnuitemProductionYarnWaste_Click()
If Record_Exists("IG_product where divcode='" & Divcode & "'", "Please Define the product") = False Then Exit Sub
If Record_Exists("IG_packtype", "Please Define the PackType") = False Then Exit Sub
If Record_Exists("IG_packnotype", "Please Define the PackNumberType") = False Then Exit Sub
Screen.MousePointer = 11

    'ProdYarnWaste.Show
Screen.MousePointer = 0
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
    
    Call DelSysUser
    
End Sub

Private Sub MDITimerChk_Timer()
intervalMinutes = intervalMinutes + 1
    
    Set RSPARA = New Recordset
     RSPARA.Open "select isnull(IdleMinutes,0) imin from  pp_passwd where divcode='" & Divcode & "' and user_id='" & usrid & "' and module='" & ModuleNo & "'", DB, adOpenStatic
     If Not RSPARA.EOF Then
        idmin = RSPARA(0)
     Else
        idmin = 0
     End If
    If intervalMinutes = idmin Then
        DB.Execute "update User_log set idletime='" & idmin & "' where moduleno='" & ModuleNo & "' and UserID='" & usrid & "' and logouttime  is null and divcode='" & Divcode & "'   and ipaddress='" & LocalIPAdd & "' and hostname='" & LocalHost & "'"
    End If
    
    If intervalMinutes = IdealMinutes And Autologoff = "Y" Then
        DB.Execute "update User_log set autologoff='Y',logouttime=getdate() where moduleno='" & ModuleNo & "' and UserID='" & usrid & "' and logouttime is null and divcode='" & Divcode & "'  and ipaddress='" & LocalIPAdd & "' and hostname='" & LocalHost & "'"
        Call DelSysUser
        MsgBox "Application going to be closed because of application idle more than " & CStr(IdealMinutes) & " minutes ", vbInformation, head
        Unload Me
        passthru.Show
    End If
End Sub

Private Sub mniSalesBook_Click()
GSNO = SlNofn("mnisalesbook")
 Call CheckNoofUsers
Screen.MousePointer = 11
salrpt.Show
Screen.MousePointer = 0
End Sub

Private Sub mnu_DelAdd_Click()
    GSNO = SlNofn("mnu_DelAdd")
    Call CheckNoofUsers
    Screen.MousePointer = vbHourglass
    Deladd.Show
    Screen.MousePointer = vbArrow
End Sub

Private Sub mnu_delchallan_Click()
    Screen.MousePointer = 0
    Repindex = 182
    INVOICEPRN.Show
    Screen.MousePointer = 0
End Sub

Private Sub mnu_help_Click()
Dim fso As New FileSystemObject
Call CheckNoofUsers
    If fso.FileExists(Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "User Manuals\SCRAP.pdf") = True Then
        Dim she As New Shell
            she.Open (Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "User Manuals\SCRAP.pdf")
    Else
        MsgBox "Invalid File " & Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "User Manuals\SCRAP.pdf", vbInformation, head
    End If

End Sub

Private Sub mnu_hsn_Click()
    GSNO = SlNofn("mnu_hsn")
    Call CheckNoofUsers
    Screen.MousePointer = 11
    HSN.Show
    Screen.MousePointer = 0
End Sub

Private Sub mnu_queries_invoicedet_Click()
    Call CheckNoofUsers
    Screen.MousePointer = 11
    invoicedetails.Show
    Screen.MousePointer = 0
End Sub

Private Sub mnu_recdeptwise_Click()
Repindex = 2
Screen.MousePointer = 11
scrpreg.Show
Screen.MousePointer = 0

End Sub

Private Sub mnu_recdtwise_Click()
Repindex = 1
Screen.MousePointer = 11
scrpreg.Show
Screen.MousePointer = 0

End Sub

Private Sub mnu_recepit_Click()
GSNO = SlNofn("mnu_recepit")
 Call CheckNoofUsers
 Frmrecpt.heading = "Receipt Entry"
 If UCase(CustId) = UCase("cheran") Then
    frmRecptCheran.Show
 Else
    Frmrecpt.Show
 End If
End Sub

Private Sub mnu_SalesTRansactionPivot_Click()
  Repindex = 3
    Screen.MousePointer = 11
    Frm_Rpt_Pivot.Show
    Screen.MousePointer = 0
End Sub

Private Sub mnu_StockonDaterpt_Click()
    Repindex = 3
    Screen.MousePointer = 11
    frmstk.Show
    Screen.MousePointer = 0
End Sub

Private Sub mnu_StockStatement_Click()
Repindex = 2
Screen.MousePointer = 11
 frmstk.Show
 Screen.MousePointer = 0
End Sub

Private Sub Mnu_VatRpt_Click()
GSNO = SlNofn("mnu_vatrpt")
 Call CheckNoofUsers
 DailyStockReport.heading = "VAT REPORT - SALES"
 DailyStockReport.Show
End Sub

Private Sub mnucex_Click()
    GSNO = SlNofn("mnucex")
     Call CheckNoofUsers
    Screen.MousePointer = vbHourglass
    CexInvType.Show
    Screen.MousePointer = vbArrow
End Sub

Private Sub mnucheck_Click()
GSNO = SlNofn("mnucheck")
 Call CheckNoofUsers
Screen.MousePointer = 11
CheckList.Show
Screen.MousePointer = 0
End Sub

Private Sub mnucomm_Click()

    GSNO = SlNofn("mnucomm")
    Call CheckNoofUsers
    Screen.MousePointer = vbHourglass
    InvType.Show
    Screen.MousePointer = vbArrow
End Sub

Private Sub mnucovering_Click()
GSNO = SlNofn("mnucovering")
Call CheckNoofUsers
Screen.MousePointer = 11
Covering.Show
Screen.MousePointer = 0
End Sub

Private Sub mnucust_Click()
GSNO = SlNofn("MNUCUST")
Call CheckNoofUsers
Screen.MousePointer = 11
frmCustomer.Show
Screen.MousePointer = 0
End Sub

Private Sub mnuiclos_Click()
Form2.Show
End Sub

Private Sub mnuinvapp_Click()
    GSNO = SlNofn("mnuinvapp")
    Call CheckNoofUsers
    Screen.MousePointer = 11
    Repindex = 4
    FrmReceiptApprbef.Show
    Screen.MousePointer = 0
End Sub

Private Sub mnuLogoff_Click()

Call DelSysUser

Unload Me

passthru.Show
End Sub

Private Sub mnulot_Click()
Lot.Show
End Sub


Private Sub mnuNotify_Click()
    Screen.MousePointer = vbHourglass
    Notify.Show
    Screen.MousePointer = vbArrow
End Sub

Private Sub mnuoutpass_Click()
GSNO = SlNofn("mnuoutpass")
Call CheckNoofUsers
Screen.MousePointer = vbHourglass
Dim f As New frmOutpass
f.Show
Screen.MousePointer = vbArrow
End Sub

Private Sub mnup_Click()
GSNO = SlNofn("mnup")
 Call CheckNoofUsers
If Record_Exists("ig_param", "Please Define Parameter") = False Then Exit Sub
If Record_Exists("ig_notify", "Please Define Notify") = False Then Exit Sub
Producttype.Show

End Sub
Private Sub mnuCustType_Click()
CustomerType.Show
End Sub

Private Sub mnudutycode_Click()
DutyCode.Show
End Sub

Private Sub MnuExit_Click()
    Call DelSysUser
    Unload Me
    End
End Sub

Private Sub mnuPacknotype_Click()
    PacknoType.Show
End Sub
Private Sub mnuPdate_Click()
    pdate1.Show
End Sub

Private Sub mnuProdYarnWaste_Click()
If Record_Exists("ig_product where divcode='" & Divcode & "'", "Please Define product") = False Then Exit Sub
If Record_Exists("ig_packtype", "Please Define pack type") = False Then Exit Sub
If Record_Exists("ig_packnotype", "Please Define Pack number type") = False Then Exit Sub
If Record_Exists("ig_lot", "Please Define Lot") = False Then Exit Sub
ProdYarnWaste.Show

End Sub

Private Sub mnupreprinted_Click()
Screen.MousePointer = 11
sp = "S"
pre = "Y"

Screen.MousePointer = 0
End Sub

Private Sub mnuProdRate_Click()
If Record_Exists("ig_product where divcode='" & Divcode & "'", "Please Define product") = False Then Exit Sub
Screen.MousePointer = 11

    f.Show
Screen.MousePointer = 0
End Sub

Private Sub mnuProductionRecpt_Click()
If Record_Exists("ig_product where divcode='" & Divcode & "'", "Please Define product") = False Then Exit Sub
    Screen.MousePointer = 11
    
            f.Show
    Screen.MousePointer = 0
End Sub

Private Sub mnuproductwise_Click()
Screen.MousePointer = 11

Screen.MousePointer = 0
End Sub

Private Sub mnupartywise_Click()
Form3.Show
End Sub

Private Sub mnuparameter_Click()
GSNO = SlNofn("mnuparameter")
Call CheckNoofUsers
frmParam.Show
End Sub

Private Sub mnupdt_Click()
'GSNO = SlNofn("mnupdt")
'Call CheckNoofUsers
'pdate1.Show
    Screen.MousePointer = 11
    
    On Error GoTo processdate_Click_Error
'''========================================================
    Dim frm As Form
    Set frm = Me.ActiveForm
    str1 = frm.Caption
    If str1 = "MDI" Then
        Screen.MousePointer = 0
        pdate1.Show vbModal
        Exit Sub
    Else
        Screen.MousePointer = 0
        MsgBox "Please Close the all open window", vbInformation, head
        Exit Sub
    End If
    Screen.MousePointer = 0


'''========================================================
   On Error GoTo 0
   Exit Sub

processdate_Click_Error:
Screen.MousePointer = 0
    pdate1.Show vbModal
End Sub


Private Sub mnureceipt_Click()
'frmreceipt.Show
GSNO = SlNofn("mnureceipt")
End Sub

Private Sub mnusales_Click()
If Record_Exists("IG_tax", "Please Define the tax") = False Then Exit Sub
    If Record_Exists("ig_producttype", "Please Define the Producttype") = False Then Exit Sub
        If Record_Exists("ig_packtype", "Please Define the Packtype") = False Then Exit Sub

    Screen.MousePointer = 11
    salewaste.Show
    Screen.MousePointer = 0

End Sub
Private Sub mnusalesreturn_Click()
    If Record_Exists("IG_invhd", "No Invoice Found") = False Then Exit Sub
    Screen.MousePointer = vbHourglass
    SalesReturn.Show
    Screen.MousePointer = vbArrow
End Sub

Private Sub mnuState_Click()
Screen.MousePointer = vbHourglass
Screen.MousePointer = vbArrow
End Sub

Private Sub mnuStkClose_Click()
If Record_Exists("ig_product where divcode='" & Divcode & "'", "Please Define product") = False Then Exit Sub
    stockclosing.Show
End Sub

Private Sub mnustockclosingentry_Click()
Screen.MousePointer = vbHourglass
If Record_Exists("ig_product where divcode='" & Divcode & "'", "Please Define product") = False Then Exit Sub
If Record_Exists("fa_slmas", "Customer Not Found") = False Then Exit Sub
Screen.MousePointer = vbArrow
End Sub

Private Sub mnusalesrate_Click()
    GSNO = SlNofn("mnusalesrate")
    Screen.MousePointer = 11
    frm_salesrate.Show
    Screen.MousePointer = 0
End Sub

Private Sub mnuscrap_Click()
'Screen.MousePointer = 11
'INVOICEPRN.Show
'Screen.MousePointer = 0
End Sub

Private Sub mnuscrap_Plain_Click()
GSNO = SlNofn("mnuscrap_plain")
 Call CheckNoofUsers
Screen.MousePointer = 11
Repindex = 100
INVOICEPRN.Show
Screen.MousePointer = 0
End Sub

Private Sub mnuscrap_preprint_Click()
GSNO = SlNofn("mnuscrap_preprint")
 Call CheckNoofUsers
Screen.MousePointer = 11
Repindex = 50
INVOICEPRN.Show
Screen.MousePointer = 0
End Sub

Private Sub mnutax_Click()
GSNO = SlNofn("mnutax")
 Call CheckNoofUsers
    Screen.MousePointer = vbHourglass
     Taxcode.Show
    Screen.MousePointer = vbArrow

End Sub

Private Sub mnutaxcode_Click()
End Sub

Private Sub mnuTr6Challan_Click()
If Record_Exists("ig_dutytype where duty_cat='p'", "Please Define Duty Type") = False Then Exit Sub
    TR6Challan.Show
End Sub

Private Sub MnuTran_Click()
    Tranyear.Show
End Sub

Private Sub mnutebder_Click()
TenReport.Show
End Sub

Private Sub mnutender_Click()
Screen.MousePointer = 11
'Rate.Show
Screen.MousePointer = 0
End Sub

Private Sub mnuUnit_Click()
GSNO = SlNofn("mnuunit")
 Call CheckNoofUsers
Screen.MousePointer = vbHourglass
Dim f As New UNIT
    f.Show
Screen.MousePointer = vbArrow
End Sub

Private Sub mnuuserlevel_Click()
    UserLevel.Show
End Sub

Private Sub mnuuserlvl_Click()
GSNO = SlNofn("RMIUserlevel")
Call CheckNoofUsers
RMIUsersLevel.Show
End Sub

Private Sub mnuwaste_Click()
Repindex = 1
WStkRep.Show
End Sub

Private Sub mnuwaste1_Click()

Wastentry.Show
End Sub

Private Sub mnuwastedespatch_Click()
Screen.MousePointer = 11
Form1.Show
Screen.MousePointer = 0
End Sub

Private Sub mnuwasteinvoiceprintRep_Click()
WasteInvoiceRep1.Show
End Sub

Private Sub mnuwithcont_Click()
Screen.MousePointer = 11
Delorder1.Show
Screen.MousePointer = 0
End Sub

Private Sub mnuwithoutcont_Click()
Screen.MousePointer = 11
Delorder.Show
Screen.MousePointer = 0
End Sub

Private Sub MnuWStk_Click()
Repindex = 1
WStkRep.Show
End Sub

Private Sub MnuWStkonDt_Click()
Repindex = 0
WStkRep.Show
End Sub

Private Sub parameter_Click()
Screen.MousePointer = 11
Parameters.Show
Screen.MousePointer = 0
End Sub
Private Sub SetBroker_Click()
If Record_Exists("FA_PRTY where crdrflg like 'C%'", "Please Define the Partytype") = False Then
    Exit Sub
Else
    Screen.MousePointer = 11
    Broker.Show
    Screen.MousePointer = 0
End If
End Sub

Private Sub DIS1()
'Menu level disables for database already entered
Dim DB As New Connection
DB.Open connectstring
Dim Rs As Recordset
Set Rs = New Recordset
Rs.Open "SELECT MENU_NAME FROM USERLEVEL WHERE MODULE = 5 AND DIVCODE = '" & Divcode & "' AND ULEVEL = " & ulevel & " AND (GROUP_FLG = 'N' OR FORM_FLG = 'N')", DB, adOpenStatic, adLockBatchOptimistic
If Rs.RecordCount = 0 Then Exit Sub
For I = 1 To Rs.RecordCount
    If Rs(0) = "MasProd" Then MasProd.Enabled = False
    'If rs(0) = "MasCust" Then MasCust.Enabled = False
    If Rs(0) = "SetBroker" Then SetBroker.Enabled = False
    If Rs(0) = "mnuSales" Then mnuSales.Enabled = False
    If Rs(0) = "mnuProdRate" Then mnuProdRate.Enabled = False
    If Rs(0) = "mnuContract" Then mnuContract.Enabled = False
    If Rs(0) = "mnuDeliveryOrder" Then mnuDeliveryOrder.Enabled = False
    If Rs(0) = "mnuinvoice" Then mnuinvoice.Enabled = False
    If Rs(0) = "mnuSalesReturn" Then mnuSalesReturn.Enabled = False
    If Rs(0) = "mnuitemProductionYarnWaste" Then mnuitemProductionYarnWaste.Enabled = False
    If Rs(0) = "mnuProductionRecpt" Then mnuProductionRecpt.Enabled = False
    If Rs(0) = "mnuConvRecpt" Then mnuConvRecpt.Enabled = False
    If Rs(0) = "mnuTr6Challan" Then mnuTr6Challan.Enabled = False
    If Rs(0) = "mnuDutyTran" Then mnuDutyTran.Enabled = False
    If Rs(0) = "mnuStkClose" Then mnuStkClose.Enabled = False
    If Rs(0) = "mnuFinalInvoice" Then mnuFinalInvoice.Enabled = False
    If Rs(0) = "RepDaily" Then RepDaily.Enabled = False
    If Rs(0) = "RepPeri" Then RepPeri.Enabled = False
    If Rs(0) = "mnuMis" Then mnuMis.Enabled = False
    If Rs(0) = "MnuExcise" Then MnuExcise.Enabled = False
    If Rs(0) = "mnuUnit" Then mnuUnit.Enabled = False
    If Rs(0) = "mnuCountry" Then mnuCountry.Enabled = False
    If Rs(0) = "mnuState" Then mnuState.Enabled = False
    If Rs(0) = "mnuArea" Then mnuArea.Enabled = False
    If Rs(0) = "mnuitemCarrier" Then mnuitemCarrier.Enabled = False
    If Rs(0) = "mnuBank" Then mnuBank.Enabled = False
    ''If rs(0) = "mnuCexInv" Then mnuCexInv.Enabled = False
    'If rs(0) = "mnuInvtype" Then mnuinvtype.Enabled = False
    If Rs(0) = "mnuFit" Then mnuFit.Enabled = False
    If Rs(0) = "mnuConttype" Then mnuConttype.Enabled = False
    If Rs(0) = "mnuDot" Then mnuDot.Enabled = False
    If Rs(0) = "mnuTax" Then mnutax.Enabled = False
    If Rs(0) = "mnuNotify" Then mnuNotify.Enabled = False
    If Rs(0) = "mnudutycode" Then mnudutycode.Enabled = False
    If Rs(0) = "mnuPacknotype" Then mnuPacknotype = False
    If Rs(0) = "mnuCustType" Then mnuCustType.Enabled = False
    If Rs(0) = "mnuLot" Then mnuLot.Enabled = False
    If Rs(0) = "mnup" Then mnup.Enabled = False
    If Rs(0) = "mnuCdnfactor" Then mnuCdnfactor.Enabled = False
    If Rs(0) = "mnustockclosingentry" Then mnustockclosingentry.Enabled = False
    If Rs(0) = "mnuuserlevel" Then mnuuserlevel.Enabled = False
    If Rs(0) = "parameter" Then Parameter.Enabled = False
    If Rs(0) = "mnutran" Then mnutran.Enabled = False
    If Rs(0) = "mnuPdate" Then mnuPdate.Enabled = False
    If Rs(0) = "Mnumaster" Then Mnumaster.Enabled = False
    If Rs(0) = "mnutrany" Then mnutrany.Enabled = False
    If Rs(0) = "Reports" Then MnuReports.Enabled = False
    If Rs(0) = "mnuhoukp" Then mnuhoukp.Enabled = False
    If Rs(0) = "MnuSet" Then MnuSet.Enabled = False
    Rs.MoveNext
Next
    
'    If MasProd.Enabled = False And MasCust.Enabled = False And SetBroker.Enabled = False And mnuSales.Enabled = False Then
'        Mnumaster.Enabled = False
'    End If

    If mnuProdRate.Enabled = False And mnuContract.Enabled = False And mnuDeliveryOrder.Enabled = False And mnuinvoice.Enabled = False And mnuSalesReturn.Enabled = False And mnuitemProductionYarnWaste.Enabled = False And mnuProductionRecpt.Enabled = False And mnuConvRecpt.Enabled = False And mnuTr6Challan.Enabled = False And mnuDutyTran.Enabled = False And mnuStkClose.Enabled = False And mnuFinalInvoice.Enabled = False Then
        mnutrany.Enabled = False
    End If
    
    If RepDaily.Enabled = False And RepPeri.Enabled = False And MnuExcise.Enabled = False Then
        MnuReports.Enabled = False
    End If

    If mnuUnit.Enabled = False And mnuCountry.Enabled = False And mnuState.Enabled = False And mnuArea.Enabled = False And mnuitemCarrier.Enabled = False And mnuBank.Enabled = False Then
    mnuGeneral.Enabled = False
    End If

'    If mnuCexInv.Enabled = False And mnuinvtype.Enabled = False And mnuFit.Enabled = False And mnuConttype.Enabled = False And mnuDot.Enabled = False Then
'    mnuinv.Enabled = False
'    End If
    
    If mnutax.Enabled = False And mnuNotify.Enabled = False And mnudutycode.Enabled = False Then
    mnuStatutory.Enabled = False
    End If
    
    If mnuGeneral.Enabled = False And mnuinv.Enabled = False And mnuStatutory.Enabled = False And mnuPacknotype = False And mnuCustType.Enabled = False And mnuLot.Enabled = False And mnup.Enabled = False And mnuCdnfactor.Enabled = False And mnustockclosingentry.Enabled = False And mnuuserlevel.Enabled = False Then
    MnuSet.Enabled = False
    End If

    If Parameter.Enabled = False And mnutran.Enabled = False And mnuPdate.Enabled = False Then
    mnuhoukp.Enabled = False
    End If

End Sub

Private Sub scinvoice_Click()
GSNO = SlNofn("scinvoice")
Call CheckNoofUsers
Screen.MousePointer = vbHourglass

'Dim f As New ScrapInvoice
   ' f.Show
Gbl_MenuName = "scinvoice"
If UCase(CustId) = "NATURAL" Then
    ScrapInvoice_Nat.Show
Else
    ScrapInvoice.Show
End If



Screen.MousePointer = vbArrow

End Sub

Private Sub srrate_Click()
GSNO = SlNofn("srrate")
Call CheckNoofUsers
Screen.MousePointer = vbHourglass
Dim f As New sRate
    f.Show
Screen.MousePointer = vbArrow

End Sub

Private Sub srtype_Click()
GSNO = SlNofn("srtype")
 Call CheckNoofUsers
Screen.MousePointer = vbHourglass
Dim f As New Scrap
    f.Show
Screen.MousePointer = vbArrow

End Sub

Private Sub went_Click()
Screen.MousePointer = vbHourglass
Wasteentry1.Show
Screen.MousePointer = vbArrow
End Sub

Private Sub winv_Click()
'WasSalInvoice.Show
If Record_Exists("IG_INVTYPE WHERE DIVCODE='" & Divcode & "'", "Please Define Invoice Type") = False Then Exit Sub
If Record_Exists("IG_CEXINVTYPE WHERE DIVCODE='" & Divcode & "'", "Please Define Central Exise Invoice Type") = False Then Exit Sub
'If Record_Exists("IG_bank", "Please Define Bank") = False Then Exit Sub
If Record_Exists("IG_product where divcode='" & Divcode & "' AND PRODUCT_CODE LIKE 'W%'", "Please Define the product") = False Then Exit Sub
Invoice.Show
End Sub
Private Sub PPCUserLevel()
Dim SqlIns As String
Dim grpname As String
Dim TmpGrp As String
Dim FrmName As String

Dim MnuCtrl As Menu
Dim AdmFlg As String * 1

On Error GoTo PPCUserLevel_Error

    cnt = 0
    For I = 0 To Me.Controls.count - 1
        If TypeOf Me.Controls(I) Is Menu Then
            FrmName = Trim(Me.Controls(I).Caption)
            If FrmName <> "-" And FrmName <> "" And Me.Controls(I).Visible = True Then
                If FrmName = "&Exit" Then
                    Exit For
                End If
                cnt = cnt + 1
            End If
        End If
    Next I

    Set Rs = New Recordset
    Rs.Open "Select * from ModuleMenu Where Module = " & ModuleNo & "", DB, adOpenStatic, adLockReadOnly
    
    If Not Rs.EOF Then
        
        If Rs.RecordCount <> cnt Then
            GoTo Insert
        Else
            Exit Sub
        End If
    Else
        GoTo Insert
    End If
    
Insert:
    SqlIns = ""
    
    SqlIns = "Delete from ModuleMenu Where Module = " & ModuleNo
    DB.Execute SqlIns
    
    SqlIns = ""
    
    For I = 0 To Me.Controls.count - 1
        If TypeOf Me.Controls(I) Is Menu Then
        
            Set MnuCtrl = Me.Controls(I)
            
            FrmName = Mid(Trim(MnuCtrl.Caption), 2, Len(Trim(MnuCtrl.Caption)))
            
            AdmFlg = "Y"
            
            If FrmName = "Masters" Or FrmName = "Transactions" Or FrmName = "Reports" _
                Or FrmName = "Queries" Or FrmName = "Views" Or FrmName = "Setup" Or FrmName = "House Keeping" _
                Or FrmName = "Windows" Or FrmName = "Exit" Then
                
                grpname = "Groups"
                TmpGrp = FrmName
                
                AdmFlg = "N"
                
            Else
                grpname = TmpGrp
                
                If grpname = "Reports" Or grpname = "Queries" Or grpname = "Views" Or grpname = "House Keeping" _
                    Or grpname = "Windows" Or grpname = "Exit" Then
                        
                    AdmFlg = "N"
                        
                End If
                
            End If
                        
            If InStr(1, FrmName, " ", vbTextCompare) > 0 Then
                FrmName = Mid(FrmName, InStr(1, FrmName, " ", vbTextCompare))
                If FrmName = " Keeping" Then FrmName = "House Keeping"
            End If
            
            FrmName = Trim(FrmName)
            mnuname = Me.Controls(I).Name
            
            If isIndex(Me.Controls(I)) Then
                mnuname = mnuname & "_" & Me.Controls(I).Index
            End If
  
            If mnuname = "mnuscrap_Plain" Or mnuname = "mnuscrap_preprint" Then
                grpname = "ScrapInvoice"
            End If
                        
            If mnuname = "Mnu_VatRpt" Then
                grpname = "Customized Report"
            End If
            
            
            
            If FrmName <> "Exit" And grpname <> "Exit" And FrmName <> "" And Me.Controls(I).Visible = True Then
                SqlIns = "Insert Into ModuleMenu Values(" & ModuleNo & ", '" & grpname & "', '" & FrmName & "', '" & mnuname & "', " & I + 1 & " , '" & AdmFlg & "', 0 )"
                DB.Execute SqlIns
            End If

        End If
    Next I
Exit Sub
PPCUserLevel_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure PPCUserLevel of Form FrmMDI", vbInformation, head
End Sub

Public Function isIndex(mn As Menu) As Boolean
On Error GoTo isIndexErr
    SS = mn.Index
    isIndex = True
Exit Function
isIndexErr:
    isIndex = False
End Function
Private Sub DIS()
  'Menu level disables for database already entered
  Dim Rs As Recordset
  Dim I As Integer
  Dim menu_name As String
  
    Set Rs = New Recordset
'  Rs.Open "SELECT MENU_NAME FROM USERLEVEL WHERE MODULE = " & ModuleNo & " AND DIVCODE = '" & divcode & "' AND ULEVEL = " & ulevel & " AND (GROUP_FLG = 'N' OR FORM_FLG = 'N')", DB, adOpenStatic, adLockReadOnly
'  If Rs.RecordCount = 0 Then Exit Sub
'    For I = 0 To Me.Controls.count - 1
'        If isIndex(Me.Controls(I)) Then
'            menu_name = Me.Controls(I).Name & "_" & Me.Controls(I).Index
'        Else
'            menu_name = Me.Controls(I).Name
'        End If
'    Set Rs = New Recordset
'    Rs.Open "SELECT MENU_NAME FROM USERLEVEL WHERE menu_name = '" & menu_name & "' and MODULE = " & ModuleNo & " AND DIVCODE = '" & divcode & "' AND ULEVEL = " & ulevel & " AND (GROUP_FLG = 'N' OR FORM_FLG = 'N')", DB, adOpenStatic, adLockReadOnly
'    If Rs.RecordCount > 0 Then
'        Me.Controls(I).Enabled = False
'    End If
'    Next
    
     Rs.Open "SELECT MENU_NAME FROM USERLEVEL WHERE MODULE = " & ModuleNo & " AND DIVCODE = '" & Divcode & "' AND ULEVEL = " & ulevel & " AND (GROUP_FLG = 'N' OR FORM_FLG = 'N')", DB, adOpenStatic, adLockReadOnly
    Do While Not Rs.EOF
        If InStr(1, Rs("menu_name"), "_") > 0 Then
            If IsNumeric(Mid(Rs("menu_name"), InStrRev(Rs("menu_name"), "_") + 1, 3)) Then
                Me.Controls(Mid(Rs("menu_name"), 1, InStrRev(Rs("menu_name"), "_") - 1))(Val(Mid(Rs("menu_name"), InStrRev(Rs("menu_name"), "_") + 1, 3))).Enabled = False
            Else
                Me.Controls(Rs("menu_name")).Enabled = False
            End If
        Else
            Me.Controls(Rs("menu_name")).Enabled = False
        End If
LabCont:
        Rs.MoveNext
    Loop
End Sub

Public Function SlNofn(MenuName As String)
    Dim SerialNors As New Recordset
    Set SerialNors = New Recordset
    SerialNors.Open "select SNo from USERLEVEL where Menu_Name = '" & MenuName & "' and DIVCODE = '" & Divcode & "' AND MODULE =" & ModuleNo & " and  ULEVEL = " & ulevel & " ", DB, adOpenStatic
    If SerialNors.RecordCount > 0 Then
        SlNofn = SerialNors("SNo")
    Else
        SlNofn = 0
    End If
End Function

Public Sub Open_conn()
Set DB = New Connection
DB.CursorLocation = adUseClient
DB.Provider = "MSDatashape"
DB.Open connectstring
End Sub
