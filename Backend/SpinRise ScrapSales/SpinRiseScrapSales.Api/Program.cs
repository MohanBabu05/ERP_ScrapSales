using Microsoft.AspNetCore.Mvc;
using SpinRiseScrapSales.Api.Middlewares;
using SpinRiseScrapSales.Api.Models;
using SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.Interfaces;
using SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.Services;
using SpinRiseScrapSales.Application.Areas.Common.Reporting.Interfaces;
using SpinRiseScrapSales.Infrastructure.Areas.Common.Reporting;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Application.Services;
using SpinRiseScrapSales.Application.Services.Setup;
using SpinRiseScrapSales.Domain.Interfaces;
using SpinRiseScrapSales.Domain.Interfaces.Setup;
using SpinRiseScrapSales.Infrastructure.Areas.Common.ModuleMenu;
using SpinRiseScrapSales.Infrastructure.DbContext;
using SpinRiseScrapSales.Infrastructure.Repositories;
using SpinRiseScrapSales.Infrastructure.Repositories.Setup;

var builder = WebApplication.CreateBuilder(args);

// Add services to the container.

builder.Services.AddControllers()
    .ConfigureApiBehaviorOptions(options =>
    {
        // A failed [Required]/[MaxLength]/... check returns the ApiResponse envelope with the
        // first message, like every other error, instead of ASP.NET's ProblemDetails.
        options.InvalidModelStateResponseFactory = context =>
        {
            var errors = context.ModelState
                .Where(e => e.Value?.Errors.Count > 0)
                .ToDictionary(e => e.Key, e => e.Value!.Errors.Select(x => x.ErrorMessage).ToArray());
            var first = errors.Values.SelectMany(v => v).FirstOrDefault() ?? "Invalid request.";
            return new BadRequestObjectResult(ApiResponse.Fail(first, errors));
        };
    });
// Learn more about configuring Swagger/OpenAPI at https://aka.ms/aspnetcore/swashbuckle
builder.Services.AddEndpointsApiExplorer();
builder.Services.AddSwaggerGen();

// ---------- Login ----------
builder.Services.AddScoped<IDbConnectionFactory, SqlConnectionFactory>();
builder.Services.AddScoped<IDivisionRepository, DivisionRepository>();
builder.Services.AddScoped<IDivisionService, DivisionService>();
builder.Services.AddScoped<ICompanyRepository, CompanyRepository>();
builder.Services.AddScoped<ICompanyService, CompanyService>();
builder.Services.AddScoped<IUserRepository, UserRepository>();
builder.Services.AddScoped<IUserService, UserService>();
builder.Services.AddScoped<IPasswordRepository, PasswordRepository>();
builder.Services.AddScoped<IPasswordService, PasswordService>();
builder.Services.AddScoped<IFinYearRepository, FinYearRepository>();
builder.Services.AddScoped<IFinYearService, FinYearService>();

// ---------- Common: sidebar menu from ModuleMenu (same endpoint as Spinrise) ----------
builder.Services.AddScoped<IModuleMenuRepository, ModuleMenuRepository>();
builder.Services.AddScoped<IModuleMenuService, ModuleMenuService>();

// ---------- Masters ----------
builder.Services.AddScoped<SpinRiseScrapSales.Domain.Interfaces.Master.ICustomerRepository, SpinRiseScrapSales.Infrastructure.Repositories.Master.CustomerRepository>();
builder.Services.AddScoped<SpinRiseScrapSales.Application.Interfaces.Master.ICustomerService, SpinRiseScrapSales.Application.Services.Master.CustomerService>();

// ---------- Setup ----------
builder.Services.AddScoped<IUnitRepository, UnitRepository>();
builder.Services.AddScoped<IUnitService, UnitService>();
builder.Services.AddScoped<IProductTypeRepository, ProductTypeRepository>();
builder.Services.AddScoped<IProductTypeService, ProductTypeService>();
builder.Services.AddScoped<ITaxRepository, TaxRepository>();
builder.Services.AddScoped<ITaxService, TaxService>();
builder.Services.AddScoped<IHsnRepository, HsnRepository>();
builder.Services.AddScoped<IHsnService, HsnService>();
builder.Services.AddScoped<IInvoiceGroupRepository, InvoiceGroupRepository>();
builder.Services.AddScoped<IInvoiceGroupService, InvoiceGroupService>();
builder.Services.AddScoped<IInvoiceTypeRepository, InvoiceTypeRepository>();
builder.Services.AddScoped<IInvoiceTypeService, InvoiceTypeService>();
builder.Services.AddScoped<IScrapTypeRepository, ScrapTypeRepository>();
builder.Services.AddScoped<IScrapTypeService, ScrapTypeService>();
builder.Services.AddScoped<IScrapRateRepository, ScrapRateRepository>();
builder.Services.AddScoped<IScrapRateService, ScrapRateService>();
builder.Services.AddScoped<IDeliveryAddressRepository, DeliveryAddressRepository>();
builder.Services.AddScoped<IDeliveryAddressService, DeliveryAddressService>();

// Scrap Sales > Reports — filter lists (the reports print through the Crystal Report Service).
builder.Services.AddScoped<SpinRiseScrapSales.Domain.Interfaces.Reports.IReportLookupRepository, SpinRiseScrapSales.Infrastructure.Repositories.Reports.ReportLookupRepository>();
builder.Services.AddScoped<SpinRiseScrapSales.Application.Interfaces.Reports.IReportLookupService, SpinRiseScrapSales.Application.Services.Reports.ReportLookupService>();
builder.Services.AddScoped<SpinRiseScrapSales.Domain.Interfaces.Reports.ISalesSummaryRepository, SpinRiseScrapSales.Infrastructure.Repositories.Reports.SalesSummaryRepository>();
builder.Services.AddScoped<SpinRiseScrapSales.Application.Interfaces.Reports.ISalesSummaryService, SpinRiseScrapSales.Application.Services.Reports.SalesSummaryService>();

// ---------- Transactions ----------
builder.Services.AddScoped<SpinRiseScrapSales.Domain.Interfaces.Transactions.ITransactionsRepository, SpinRiseScrapSales.Infrastructure.Repositories.Transactions.TransactionsRepository>();
builder.Services.AddScoped<SpinRiseScrapSales.Application.Interfaces.Transactions.ITransactionsService, SpinRiseScrapSales.Application.Services.Transactions.TransactionsService>();

// ---------- Queries and House Keeping ----------
builder.Services.AddScoped<SpinRiseScrapSales.Domain.Interfaces.Queries.IQueriesRepository, SpinRiseScrapSales.Infrastructure.Repositories.Queries.QueriesRepository>();
builder.Services.AddScoped<SpinRiseScrapSales.Application.Interfaces.Queries.IQueriesService, SpinRiseScrapSales.Application.Services.Queries.QueriesService>();
builder.Services.AddScoped<SpinRiseScrapSales.Domain.Interfaces.HouseKeeping.IHouseKeepingRepository, SpinRiseScrapSales.Infrastructure.Repositories.HouseKeeping.HouseKeepingRepository>();
builder.Services.AddScoped<SpinRiseScrapSales.Application.Interfaces.HouseKeeping.IHouseKeepingService, SpinRiseScrapSales.Application.Services.HouseKeeping.HouseKeepingService>();

// ---------- Crystal Reports rendering service (typed HttpClient) ----------
// Same as Spinrise: forwards render requests to the .NET Framework 4.8 CrystalReportService
// (Backend\SpinRise ScrapSales\CrystalReportService), which runs the existing .rpt files with the
// SAP Crystal runtime. Base URL + timeout come from appsettings "CrystalReportService".
var crystalBaseUrl = builder.Configuration["CrystalReportService:BaseUrl"] ?? "http://localhost:5084/";
var crystalTimeoutSeconds = builder.Configuration.GetValue<int?>("CrystalReportService:TimeoutSeconds") ?? 120;
builder.Services.AddHttpClient<ICrystalReportClient, CrystalReportClient>(c =>
{
    c.BaseAddress = new Uri(crystalBaseUrl);
    c.Timeout = TimeSpan.FromSeconds(crystalTimeoutSeconds);
});

// React front end (spinrise_web) origins come from appsettings "Cors:AllowedOrigins".
const string FrontendCorsPolicy = "FrontendCorsPolicy";
var allowedOrigins = builder.Configuration.GetSection("Cors:AllowedOrigins").Get<string[]>() ?? [];
builder.Services.AddCors(options =>
{
    options.AddPolicy(FrontendCorsPolicy, policy =>
    {
        policy.WithOrigins(allowedOrigins)
              .AllowAnyHeader()
              .AllowAnyMethod();
    });
});

var app = builder.Build();

app.UseMiddleware<ExceptionHandlingMiddleware>();

// Configure the HTTP request pipeline.
if (app.Environment.IsDevelopment())
{
    app.UseSwagger();
    app.UseSwaggerUI();
}

app.UseCors(FrontendCorsPolicy);

app.UseAuthorization();

app.MapControllers();

app.Run();
