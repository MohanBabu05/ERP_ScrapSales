// ModuleMenu.Menu_name -> this app's route, for Scrap Sales (module 15). Same idea as
// Spinrise spinrise-web/src/features/moduleSelection/config/menuRouteMap.ts: Menu_name is the
// legacy VB6 control name, so every screen needs an entry here before its sidebar item links
// to it. A Menu_name with no entry renders visible but disabled ("Not yet available in this
// application"). At merge time these entries move into Spinrise's MENU_ROUTE_MAP.
//
// Module 15 Menu_names on JAT (ksp_COMMON_GetModuleMenu 15, 26-Nov-2026):
//   Masters:       mnucust (Customer)
//   Transactions:  scinvoice (Scrap Invoice), mnuoutpass (Scrap OutPass)
//   Reports:       mnuscrap (ScrapInvoice) > mnuscrap_Plain (Plain Print), mnuscrap_preprint (Pre Print);
//                  mnucheck (Check List), mnucovering (Covering Letter), mniSalesBook (Sales Day Book),
//                  mnu_recdtwise (Datewise), mnu_recdeptwise (Departmentwise), mnu_StockStatement (Stock Statement),
//                  mnu_StockonDaterpt (Stock on Date), mnusalesrate (Sales Rate), mnu_delchallan (Delivery Challan)
//   Queries:       mnu_queries_invoicedet (Invoice Details), mnu_SalesTRansactionPivot (Sales Transaction)
//   Setup:         mnuUnit, mnup (Product Type), mnutax, mnucex (Invoice Group), mnucomm (Invoice Type),
//                  srtype (Scrap Type), srrate (Scrap Rate), mnu_DelAdd (Delivery Address), mnu_hsn (HSN)
//   House Keeping: mnuparameter (Parameter), mnupdt (Processing Date), mnu_help (Help)
//   Windows:       mnuWindow (group with no items)
//
// Only the screens listed here are enabled in the sidebar; every other item shows disabled.
export const SCRAP_MENU_ROUTES: Readonly<Record<string, string>> = {
  // Setup > Unit (VB6 Unit.frm, dbo.ig_PackType) — 27-Nov-2026.
  mnucust: '/scrap-sales/master/customer',                  // customer.frm, dbo.FA_SLMAS
  mnuUnit: '/scrap-sales/setup/unit',
  // Setup > Product Type (VB6 Producttype.frm, dbo.ig_producttype) — 27-Nov-2026.
  mnup: '/scrap-sales/setup/product-type',
  // Remaining Setup screens — 27-Nov-2026.
  mnutax: '/scrap-sales/setup/tax',                         // Taxcode.frm, dbo.ig_tax
  mnucex: '/scrap-sales/setup/invoice-group',               // cexInvType.frm, dbo.IG_CEXINVTYPE
  mnucomm: '/scrap-sales/setup/invoice-type',               // InvType.frm, dbo.IG_INVTYPE
  srtype: '/scrap-sales/setup/scrap-type',                  // State.frm, dbo.ig_scraptype
  srrate: '/scrap-sales/setup/scrap-rate',                  // srate.frm, dbo.IG_SCRAPRATE
  mnu_DelAdd: '/scrap-sales/setup/delivery-address',        // Deladd.frm, dbo.ig_deladd
  mnu_hsn: '/scrap-sales/setup/hsn',                        // HSN.frm, dbo.ig_hsncode
  // Reports — one sidebar entry, as Spinrise PO's Reports menu; the screen's "Report Module" dropdown holds the
  // reports of the ERP 7.4 Reports menu (buildMenuTree option singleScreenGroups) — 27-Nov-2026.
  ScrapReports: '/scrap-sales/reports',
  // Queries and House Keeping — 28-Nov-2026. House Keeping > Help (mnu_help) is not part of the web application.
  mnu_queries_invoicedet: '/scrap-sales/queries/invoice-details',      // invoicedetails.frm
  mnu_SalesTRansactionPivot: '/scrap-sales/queries/sales-transaction', // Frm_Rpt_Pivot.frm
  mnuparameter: '/scrap-sales/housekeeping/parameter',                 // frmParam.frm, dbo.ig_wparam
  mnupdt: '/scrap-sales/housekeeping/processing-date',                 // pdate.frm
  // Transactions — 29-Nov-2026.
  scinvoice: '/scrap-sales/transactions/invoice',                      // ScrapInvoice.frm, dbo.IG_WINVHD / DT
  mnuoutpass: '/scrap-sales/transactions/outpass',                     // frmOutpass.frm, dbo.ig_woutpasshd / dt
}

export function getMenuRoute(menuName: string): string | null {
  return SCRAP_MENU_ROUTES[menuName] ?? null
}

export function isMenuBuilt(menuName: string): boolean {
  return getMenuRoute(menuName) !== null
}
