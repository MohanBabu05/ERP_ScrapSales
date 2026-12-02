namespace SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.DTOs;

// Same DTO as Spinrise.Application/Areas/Common/ModuleMenu/DTOs/ModuleMenuItemDto.cs —
// one row of ksp_COMMON_GetModuleMenu (legacy ModuleMenu table, shared by every module).
//
// Scrap Sales (module 15) encodes its tree through Groups, not GroupNo: every
// module-15 row has group_no = 0 (JAT, 26-Nov-2026), and a child's Groups holds
// its parent's caption (FormName), e.g. Customer -> Groups 'Masters',
// Plain Print -> Groups 'ScrapInvoice'. The front end nests on that
// (buildMenuTree option nestByGroupsCaption).
public class ModuleMenuItemDto
{
    public int ModuleNo { get; set; }
    public string Groups { get; set; } = "";
    public string FormName { get; set; } = "";
    public string MenuName { get; set; } = "";
    public decimal Sno { get; set; }
    public string AdmFlg { get; set; } = "";     // informational only — do not filter on it
    public decimal GroupNo { get; set; }
}
