using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Reports;
using SpinRiseScrapSales.Application.Interfaces.Reports;
using SpinRiseScrapSales.Domain.Entities.Reports;
using SpinRiseScrapSales.Domain.Interfaces.Reports;

namespace SpinRiseScrapSales.Application.Services.Reports
{
    // Scrap Sales > Reports — filter lists for the report filters (invoice types / numbers, print
    // types, parties, departments). The reports themselves are printed through the Crystal Report
    // Service (POST api/v1/reports/render) with the parameters the screen builds.
    public class ReportLookupService : IReportLookupService
    {
        private readonly IReportLookupRepository _repository;

        public ReportLookupService(IReportLookupRepository repository)
        {
            _repository = repository;
        }

        public async Task<IEnumerable<ReportOptionDto>> GetInvoiceTypesAsync(string divCode, DateTime fromDate, DateTime toDate)
        {
            CheckPeriod(fromDate, toDate);
            return (await _repository.GetInvoiceTypesAsync(divCode, fromDate, toDate)).Select(ToOption);
        }

        public async Task<IEnumerable<ReportInvoiceDto>> GetInvoiceNumbersAsync(string divCode, string invType, DateTime fromDate, DateTime toDate)
        {
            CheckPeriod(fromDate, toDate);
            if (string.IsNullOrWhiteSpace(invType))
                throw new BusinessRuleException("Select the Invoice Type.");
            return (await _repository.GetInvoiceNumbersAsync(divCode, invType.Trim().ToUpperInvariant(), fromDate, toDate))
                .Select(i => new ReportInvoiceDto
                {
                    InvNo = i.InvNo,
                    PrintedNo = i.PrintedNo,
                    InvDate = i.InvDate,
                    PartyCode = i.PartyCode,
                    PartyName = i.PartyName,
                    TotalAmount = i.TotalAmount,
                    Cancelled = i.Cancelled == "Y",
                });
        }

        public async Task<IEnumerable<string>> GetPrintTypesAsync(string divCode) =>
            (await _repository.GetPrintTypesAsync(divCode)).Select(p => p.Trim());

        public async Task<IEnumerable<ReportOptionDto>> GetPartiesAsync(string divCode, DateTime fromDate, DateTime toDate)
        {
            CheckPeriod(fromDate, toDate);
            return (await _repository.GetPartiesAsync(divCode, fromDate, toDate)).Select(ToOption);
        }

        public async Task<IEnumerable<ReportOptionDto>> GetDepartmentsAsync(string divCode) =>
            (await _repository.GetDepartmentsAsync(divCode)).Select(ToOption);

        public async Task<ReportDivisionHeaderDto> GetDivisionHeaderAsync(string divCode)
        {
            var row = await _repository.GetDivisionHeaderAsync(divCode);
            return new ReportDivisionHeaderDto
            {
                PrintName = (row?.PrintName ?? string.Empty).Trim(),
                UnitName = (row?.UnitName ?? string.Empty).Trim(),
            };
        }

        private static ReportOptionDto ToOption(ReportLookupItem i) =>
            new() { Code = i.Code.Trim(), Name = (i.Name ?? string.Empty).Trim() };

        private static void CheckPeriod(DateTime fromDate, DateTime toDate)
        {
            if (fromDate == default || toDate == default)
                throw new BusinessRuleException("From Date and To Date are required.");
            if (fromDate.Date > toDate.Date)
                throw new BusinessRuleException("From Date should not be greater than To Date.");
        }
    }
}
