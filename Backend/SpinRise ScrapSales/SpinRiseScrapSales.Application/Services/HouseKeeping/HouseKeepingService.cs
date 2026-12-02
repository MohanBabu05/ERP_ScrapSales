using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.HouseKeeping;
using SpinRiseScrapSales.Application.Interfaces.HouseKeeping;
using SpinRiseScrapSales.Domain.Entities.HouseKeeping;
using SpinRiseScrapSales.Domain.Interfaces.HouseKeeping;

namespace SpinRiseScrapSales.Application.Services.HouseKeeping
{
    // Scrap Sales > House Keeping (Parameter, Processing Date). The business rules are in
    // KSP_SpinRiseScrapSales_Parameter_Save and _ProcessingDate_Check.
    public class HouseKeepingService : IHouseKeepingService
    {
        private readonly IHouseKeepingRepository _repository;

        public HouseKeepingService(IHouseKeepingRepository repository)
        {
            _repository = repository;
        }

        public Task<ScrapParameter?> GetParameterAsync(string divCode) =>
            _repository.GetParameterAsync(Division(divCode));

        public Task SaveParameterAsync(string divCode, ParameterRequest r, bool isNew) =>
            _repository.SaveParameterAsync(Division(divCode), new ScrapParameter
            {
                InvNoEdit = Flag(r.InvNoEdit),
                AssessableRound = r.AssessableRound ?? -1, TaxRound = r.TaxRound ?? -1, CgstRound = r.CgstRound ?? -1,
                SgstRound = r.SgstRound ?? -1, IgstRound = r.IgstRound ?? -1, TcsRound = r.TcsRound ?? -1,
                InvoiceTotalRound = r.InvoiceTotalRound ?? -1,
                TaxAddForTcs = Flag(r.TaxAddForTcs), TaxIncludesTcs = Flag(r.TaxIncludesTcs),
                PackingForTax = Flag(r.PackingForTax), PackingForTcs = Flag(r.PackingForTcs),
                EInvoice = Flag(r.EInvoice), EInvoiceUrl = (r.EInvoiceUrl ?? string.Empty).Trim(),
                TcsPerNoPan = r.TcsPerNoPan,
                OthersForTax = Flag(r.OthersForTax ?? string.Empty), StockCheck = Flag(r.StockCheck ?? string.Empty),
                WbTolerancePer = r.WbTolerancePer
            }, isNew);

        public Task<ProcessingDateInfo> CheckProcessingDateAsync(DateTime? date) =>
            _repository.CheckProcessingDateAsync(date);

        private static string Flag(string value) => value.Trim().ToUpperInvariant();

        // An over-long division code would be cut to another division inside the procedure.
        private static string Division(string divCode)
        {
            var code = (divCode ?? string.Empty).Trim();
            if (code.Length == 0 || code.Length > 2) throw new BusinessRuleException("Division not found.");
            return code;
        }
    }
}
