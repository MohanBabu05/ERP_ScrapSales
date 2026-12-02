import { createBrowserRouter, Navigate, RouterProvider } from "react-router-dom";
import LoginPage from "../components/Login/LoginPage";
import AppShell from "@/shared/components/AppShell";
import ScrapDashboardPage from "@/features/scrap-sales/dashboard/ScrapDashboardPage";
import UnitSetupPage from "@/features/scrap-sales/setup/unit/UnitSetupPage";
import ProductTypeSetupPage from "@/features/scrap-sales/setup/product-type/ProductTypeSetupPage";
import TaxSetupPage from "@/features/scrap-sales/setup/tax/TaxSetupPage";
import InvoiceGroupSetupPage from "@/features/scrap-sales/setup/invoice-group/InvoiceGroupSetupPage";
import InvoiceTypeSetupPage from "@/features/scrap-sales/setup/invoice-type/InvoiceTypeSetupPage";
import ScrapTypeSetupPage from "@/features/scrap-sales/setup/scrap-type/ScrapTypeSetupPage";
import ScrapRateSetupPage from "@/features/scrap-sales/setup/scrap-rate/ScrapRateSetupPage";
import DeliveryAddressSetupPage from "@/features/scrap-sales/setup/delivery-address/DeliveryAddressSetupPage";
import CustomerMasterPage from "@/features/scrap-sales/master/customer/CustomerMasterPage";
import HsnSetupPage from "@/features/scrap-sales/setup/hsn/HsnSetupPage";
import ScrapReportsPage from "@/features/scrap-sales/reports/ScrapReportsPage";
import InvoiceDetailsPage from "@/features/scrap-sales/queries/invoice-details/InvoiceDetailsPage";
import SalesTransactionPage from "@/features/scrap-sales/queries/sales-transaction/SalesTransactionPage";
import ParameterPage from "@/features/scrap-sales/housekeeping/parameter/ParameterPage";
import ProcessingDatePage from "@/features/scrap-sales/housekeeping/processing-date/ProcessingDatePage";
import InvoiceListPage from "@/features/scrap-sales/transactions/invoice/InvoiceListPage";
import InvoiceFormPage from "@/features/scrap-sales/transactions/invoice/InvoiceFormPage";
import OutpassListPage from "@/features/scrap-sales/transactions/outpass/OutpassListPage";
import OutpassFormPage from "@/features/scrap-sales/transactions/outpass/OutpassFormPage";

// "/" is the standalone login (removed at merge; Spinrise has its own). Everything
// after login renders inside AppShell. Each Scrap Sales screen gets its own route
// here (/scrap-sales/<menu>/<screen>) and an entry in
// features/moduleSelection/config/menuRouteMap.ts.
const router = createBrowserRouter([
  { path: "/", element: <LoginPage /> },
  {
    element: <AppShell />,
    children: [
      { path: "/main", element: <ScrapDashboardPage /> },
      // ---------- Setup ----------
      { path: "/scrap-sales/setup/unit", element: <UnitSetupPage /> },
      { path: "/scrap-sales/setup/product-type", element: <ProductTypeSetupPage /> },
      { path: "/scrap-sales/setup/tax", element: <TaxSetupPage /> },
      { path: "/scrap-sales/setup/invoice-group", element: <InvoiceGroupSetupPage /> },
      { path: "/scrap-sales/setup/invoice-type", element: <InvoiceTypeSetupPage /> },
      { path: "/scrap-sales/setup/scrap-type", element: <ScrapTypeSetupPage /> },
      { path: "/scrap-sales/setup/scrap-rate", element: <ScrapRateSetupPage /> },
      { path: "/scrap-sales/setup/delivery-address", element: <DeliveryAddressSetupPage /> },
      { path: "/scrap-sales/master/customer", element: <CustomerMasterPage /> },
      { path: "/scrap-sales/setup/hsn", element: <HsnSetupPage /> },
      // ---------- Transactions (list, new document, one document) ----------
      { path: "/scrap-sales/transactions/invoice", element: <InvoiceListPage /> },
      { path: "/scrap-sales/transactions/invoice/new", element: <InvoiceFormPage /> },
      { path: "/scrap-sales/transactions/invoice/:invType/:invNo", element: <InvoiceFormPage /> },
      { path: "/scrap-sales/transactions/outpass", element: <OutpassListPage /> },
      { path: "/scrap-sales/transactions/outpass/new", element: <OutpassFormPage /> },
      { path: "/scrap-sales/transactions/outpass/:docNo/:docDate", element: <OutpassFormPage /> },
      // ---------- Reports (one screen; the report is picked from its dropdown) ----------
      { path: "/scrap-sales/reports", element: <ScrapReportsPage /> },
      // ---------- Queries ----------
      { path: "/scrap-sales/queries/invoice-details", element: <InvoiceDetailsPage /> },
      { path: "/scrap-sales/queries/sales-transaction", element: <SalesTransactionPage /> },
      // ---------- House Keeping ----------
      { path: "/scrap-sales/housekeeping/parameter", element: <ParameterPage /> },
      { path: "/scrap-sales/housekeeping/processing-date", element: <ProcessingDatePage /> },
      { path: "/scrap-sales/*", element: <Navigate to="/main" replace /> },
    ],
  },
  { path: "*", element: <Navigate to="/" replace /> },
]);

export default function AppRouter() {
  return <RouterProvider router={router} />;
}
